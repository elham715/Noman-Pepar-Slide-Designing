#!/usr/bin/env node
/**
 * build_pdf.js — Render an academic Markdown document to a styled PDF.
 *
 * Pipeline:  Markdown -> HTML (house style) -> MathJax typesets the LaTeX ->
 * headless Chrome prints to A4 PDF with running footer.
 *
 * Usage:
 *   node build_pdf.js --md doc.md --pdf out.pdf [--title "..."] [--css custom.css]
 *
 * Requires: puppeteer-core (npm) and Google Chrome installed.
 */

const fs = require("fs");
const path = require("path");
const os = require("os");

// ---------------------------------------------------------------------------
// Markdown -> HTML
// ---------------------------------------------------------------------------
function escapeHtml(s) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

let currentMd = "";

function renderInline(s) {
  let out = escapeHtml(s);
  const slots = [];

  // 1) Display math ($$...$$) -- must run before inline math.
  out = out.replace(/\$\$([\s\S]+?)\$\$/g, (m, tex) => {
    slots.push(`<div class="math-block">\\[${tex.trim()}\\]</div>`);
    return ` @@MATH${slots.length - 1}@@ `;
  });
  // 2) Inline math ($...$)
  out = out.replace(/\$([^$\n]+?)\$/g, (m, tex) => {
    slots.push(`<span class="math-inline">\\(${tex.trim()}\\)</span>`);
    return ` @@MATH${slots.length - 1}@@ `;
  });

  // 3) Images
  out = out.replace(/!\[([^\]]*)\]\(([^)]+)\)/g, (m, alt, src) => {
    const abs = path.resolve(path.dirname(currentMd), decodeURIComponent(src));
    return `<figure><img src="file://${abs}" alt="${alt}"/></figure>`;
  });
  // 4) Links
  out = out.replace(/\[([^\]]+)\]\(([^)]+)\)/g, '<a href="$2">$1</a>');
  // 5) Bold / italic / code
  out = out.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  out = out.replace(/__([^_]+)__/g, "<strong>$1</strong>");
  out = out.replace(/(^|[^*])\*([^*\n]+)\*/g, "$1<em>$2</em>");
  out = out.replace(/`([^`]+)`/g, "<code>$1</code>");
  // 6) Restore math
  out = out.replace(/ @@MATH(\d+)@@ /g, (m, i) => slots[Number(i)]);

  return out;
}

function splitRow(line) {
  return line
    .trim()
    .replace(/^\|/, "")
    .replace(/\|$/, "")
    .split("|")
    .map((c) => c.trim());
}

function isTableSep(line) {
  return /^\s*\|?[\s:|-]+\|[\s:|-]*$/.test(line) && line.includes("-");
}

/** Detect the front-matter metadata block (lines like `**Label:** value`). */
function isMetaLine(line) {
  return /^\*\*[A-Za-z][^*]{0,40}:\*\*\s*/.test(line.trim());
}

function mdToHtml(md) {
  const lines = md.split(/\r?\n/);
  const out = [];
  let i = 0;
  let para = [];

  const flush = () => {
    if (!para.length) return;
    const text = para.join(" ");
    // Metadata lines each become their own small block.
    if (isMetaLine(text)) {
      para.forEach((l) => out.push(`<p class="meta">${renderInline(l)}</p>`));
    } else {
      out.push(`<p>${renderInline(text)}</p>`);
    }
    para = [];
  };

  while (i < lines.length) {
    const line = lines[i];

    if (!line.trim()) {
      flush();
      i++;
      continue;
    }

    // Horizontal rule
    if (/^\s*(-{3,}|\*{3,}|_{3,})\s*$/.test(line)) {
      flush();
      out.push("<hr/>");
      i++;
      continue;
    }

    // Heading
    const h = line.match(/^(#{1,6})\s+(.*)$/);
    if (h) {
      flush();
      const level = h[1].length;
      const text = h[2].trim().replace(/\s*—\s*$/, "");
      const cls =
        level === 1 ? "doc-title" :
        level === 2 ? "sec" :
        level === 3 ? "sub" :
        level === 4 ? "minor" : "minor";
      out.push(`<h${level} class="${cls}">${renderInline(text)}</h${level}>`);
      i++;
      continue;
    }

    // Standalone display-math block
    if (/^\s*\$\$/.test(line)) {
      flush();
      const first = line.trim();
      if (first.endsWith("$$") && first.length > 4) {
        const tex = first.slice(2, -2);
        out.push(`<div class="math-block">\\[${tex.trim()}\\]</div>`);
        i++;
      } else {
        let tex = first.slice(2);
        i++;
        while (i < lines.length && !/\$\$\s*$/.test(lines[i])) tex += "\n" + lines[i++];
        i++; // closing $$
        tex = tex.replace(/\$\$\s*$/, "");
        out.push(`<div class="math-block">\\[${tex.trim()}\\]</div>`);
      }
      continue;
    }

    // Table
    if (line.includes("|") && i + 1 < lines.length && isTableSep(lines[i + 1])) {
      flush();
      const sep = splitRow(lines[i + 1]);
      const head = splitRow(line);
      i += 2;
      const rows = [];
      while (i < lines.length && lines[i].includes("|") && lines[i].trim()) {
        rows.push(splitRow(lines[i]));
        i++;
      }
      const align = head.map((_, c) => {
        const s = sep[c] || "";
        if (/^:.*:$/.test(s)) return "center";
        if (/:$/.test(s)) return "right";
        return "left";
      });
      out.push('<table class="tbl"><thead><tr>');
      head.forEach((c, c2) => out.push(`<th style="text-align:${align[c2]}">${renderInline(c)}</th>`));
      out.push("</tr></thead><tbody>");
      rows.forEach((r) => {
        out.push("<tr>");
        for (let c = 0; c < head.length; c++) {
          out.push(`<td style="text-align:${align[c] || "left"}">${renderInline(r[c] || "")}</td>`);
        }
        out.push("</tr>");
      });
      out.push("</tbody></table>");
      continue;
    }

    // Lists
    const li = line.match(/^(\s*)([-*+]|\d+[.)])\s+(.*)$/);
    if (li) {
      flush();
      const ordered = /\d/.test(li[2]);
      const items = [];
      while (i < lines.length) {
        const m = lines[i].match(/^(\s*)([-*+]|\d+[.)])\s+(.*)$/);
        if (m) {
          items.push(m[3]);
          i++;
        } else if (
          lines[i].trim() &&
          items.length &&
          /^\s{2,}\S/.test(lines[i]) &&
          !lines[i].includes("|")
        ) {
          items[items.length - 1] += " " + lines[i].trim();
          i++;
        } else {
          break;
        }
      }
      const tag = ordered ? "ol" : "ul";
      out.push(`<${tag}>`);
      items.forEach((t) => out.push(`<li>${renderInline(t)}</li>`));
      out.push(`</${tag}>`);
      continue;
    }

    // Blockquote
    if (/^\s*>\s?/.test(line)) {
      flush();
      const buf = [];
      while (i < lines.length && /^\s*>\s?/.test(lines[i])) {
        buf.push(lines[i].replace(/^\s*>\s?/, ""));
        i++;
      }
      out.push(`<blockquote>${renderInline(buf.join(" "))}</blockquote>`);
      continue;
    }

    // Code fence
    if (/^\s*```/.test(line)) {
      flush();
      const lang = line.replace(/```/, "").trim();
      const buf = [];
      i++;
      while (i < lines.length && !/^\s*```/.test(lines[i])) buf.push(lines[i++]);
      i++;
      out.push(`<pre><code>${escapeHtml(buf.join("\n"))}</code></pre>`);
      continue;
    }

    para.push(line.trim());
    i++;
  }
  flush();
  return out.join("\n");
}

// ---------------------------------------------------------------------------
// CSS — "Academic Executive" house style (matches the reference document)
// ---------------------------------------------------------------------------
const BASE_CSS = `
@page { size: A4; margin: 20mm 18mm 18mm 18mm; }
* { box-sizing: border-box; }
html { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
body {
  font-family: Arial, Helvetica, sans-serif;
  font-size: 10.2pt; line-height: 1.48; color: #000; margin: 0;
}
p { margin: 0 0 8pt; text-align: justify; }
p.meta { margin: 0 0 2pt; text-align: left; color: #333; font-size: 9.8pt; }
strong { font-weight: 700; }

h1.doc-title {
  font-size: 19pt; font-weight: 700; color: #C00000; text-align: center;
  margin: 0 0 10pt; letter-spacing: 0.3pt; text-transform: uppercase;
}
h2.sec {
  font-size: 13.6pt; font-weight: 700; color: #C00000;
  margin: 17pt 0 7pt; padding-bottom: 3pt;
  border-bottom: 1.1pt solid #C00000; page-break-after: avoid;
}
h3.sub {
  font-size: 11.3pt; font-weight: 700; color: #C00000;
  margin: 13pt 0 5pt; page-break-after: avoid;
}
h4.minor, h5 {
  font-size: 10.5pt; font-weight: 700; color: #2E74B5;
  margin: 11pt 0 4pt; page-break-after: avoid;
}
h1.doc-title + p.meta { text-align: center; }

ul, ol { margin: 0 0 9pt; padding-left: 17pt; }
li { margin-bottom: 4pt; text-align: justify; }
li > strong:first-child { font-weight: 700; }

hr { border: none; border-top: 0.6pt solid #d9d9d9; margin: 13pt 0; }

table.tbl {
  border-collapse: collapse; width: 100%; margin: 8pt 0 11pt;
  font-size: 9.2pt; page-break-inside: avoid;
}
table.tbl th {
  background: #F2F2F2; color: #C00000; font-weight: 700;
  border: 0.6pt solid #BFBFBF; padding: 5pt 6pt; text-align: left;
}
table.tbl td { border: 0.6pt solid #BFBFBF; padding: 4.5pt 6pt; vertical-align: top; }
table.tbl tbody tr:nth-child(even) { background: #FAFAFA; }

figure { margin: 9pt 0 10pt; text-align: center; page-break-inside: avoid; }
figure img { max-width: 100%; max-height: 175mm; object-fit: contain; }

.math-block { text-align: center; margin: 9pt 0; page-break-inside: avoid; }
.math-display { display: block; }
.math-inline { font-size: 1em; }

blockquote {
  margin: 8pt 0 8pt 12pt; padding: 5pt 10pt;
  border-left: 2.5pt solid #C00000; background: #FAFAFA; color: #333; font-size: 9.6pt;
}
code { font-family: "Courier New", monospace; font-size: 9pt; background: #F4F4F4; padding: 0 2pt; }
pre { background: #F4F4F4; padding: 7pt 9pt; font-size: 8.6pt; }
a { color: #2E74B5; text-decoration: none; }
`;

// ---------------------------------------------------------------------------
// Args + build
// ---------------------------------------------------------------------------
const argv = process.argv.slice(2);
function arg(name, def) {
  const i = argv.indexOf(`--${name}`);
  return i >= 0 && argv[i + 1] ? argv[i + 1] : def;
}

const mdPath = path.resolve(arg("md", ""));
const pdfPath = path.resolve(arg("pdf", "out.pdf"));
const cssPath = arg("css", "");

if (!fs.existsSync(mdPath)) {
  console.error("Missing --md file:", mdPath);
  process.exit(1);
}

currentMd = mdPath;
const md = fs.readFileSync(mdPath, "utf8");
const bodyHtml = mdToHtml(md);
const extraCss = cssPath && fs.existsSync(cssPath) ? fs.readFileSync(cssPath, "utf8") : "";

const html = `<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"/>
<title>${escapeHtml(arg("title", path.basename(mdPath)))}</title>
<style>${BASE_CSS}</style><style>${extraCss}</style>
<script>
window.MathJax = {
  tex: { inlineMath: [['\\\\(','\\\\)']], displayMath: [['\\\\[','\\\\]']], processEscapes: true },
  svg: { fontCache: 'global', scale: 1.0 },
  options: { skipHtmlTags: ['script','noscript','style','textarea','pre','code'] }
};
</script>
<script src="https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-svg.js"></script>
</head><body>
${bodyHtml}
</body></html>`;

const tmpHtml = path.join(os.tmpdir(), `pdfbuild_${Date.now()}.html`);
fs.writeFileSync(tmpHtml, html, "utf8");

(async () => {
  const puppeteer = require("puppeteer-core");
  const browser = await puppeteer.launch({
    executablePath: "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    headless: "new",
    args: ["--no-sandbox", "--allow-file-access-from-files", "--font-render-hinting=none"],
  });
  const page = await browser.newPage();
  await page.goto(`file://${tmpHtml}`, { waitUntil: "networkidle0", timeout: 180000 });
  await page.evaluate(async () => {
    await new Promise((resolve) => {
      if (window.MathJax && window.MathJax.typesetPromise) {
        window.MathJax.typesetPromise().then(resolve);
      } else resolve();
    });
    await new Promise((r) => setTimeout(r, 500));
  });
  await page.pdf({
    path: pdfPath,
    format: "A4",
    printBackground: true,
    displayHeaderFooter: true,
    headerTemplate: "<div></div>",
    footerTemplate:
      '<div style="width:100%;font-family:Arial,Helvetica,sans-serif;font-size:8.5px;color:#9a9a9a;text-align:center;margin-top:8px;">' +
      '<span class="pageNumber"></span></div>',
    margin: { top: "20mm", bottom: "18mm", left: "18mm", right: "18mm" },
  });
  await browser.close();
  fs.unlinkSync(tmpHtml);
  console.log(`Wrote ${pdfPath} (${(fs.statSync(pdfPath).size / 1024 / 1024).toFixed(2)} MB)`);
})().catch((e) => {
  console.error("FAILED:", e.message);
  try { fs.unlinkSync(tmpHtml); } catch {}
  process.exit(1);
});
