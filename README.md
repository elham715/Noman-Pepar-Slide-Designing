# Pepar Biology Workspace — Noman (নোমান ভাইয়া)

Complete, self-contained workspace for **Noman's HSC & Medical Admission Biology Masterclasses** within the **Pepar Smart Study Ecosystem**.

## Folder Structure
- **`.agents/skills/`**: All AI agent skills for Noman's workflow:
  - `noman-biology-visual-sculpting` — 3D visual & slide layout architecture
  - `pepar-slide-design` & `pepar-class-slide-design` — Pepar obsidian dark design system
  - `bangla-human-copywriting` & `human-slide-copywriting` — Authentic Bangladeshi "Bhaia" copywriting rules
  - `academic-note-digitizer` — Textbook/notes extraction into structured study guides
- **`assets/`**: Official Pepar logo (`pepar_logo_dark_clean.png`), obsidian S-curve background (`bg/image.png`), Po mascot (`characters/po/image.png`), diagrams, audio, and animations.
- **`contents/`**: Chapter notes, textbook screenshots, and generated decks (`Class_01_Cell_Cycle_and_Mitosis`, `Class_02_Meiosis_Mastery`, `cell devision class 4`, `animal`).
- **`animal/`**: Chapter 2 (*Hydra*) textbook screenshots, extracted notes (`HYDRA_TEXTBOOK_EXTRACTED_NOTES.md`), scientific imagery, and 31-slide masterclass deck.
- **`presentations/`**: Master `.pptx` / `.pdf` decks and Python generator scripts (`scripts/`).
- **`NOMAN_SLIDE_DESIGN.md`** & **`NOMAN_CONTENT_PLAYBOOK.md`**: Complete design and content standards.

## How Noman Can Copy This via GitHub
1. Clone this repository on your machine:
   ```bash
   git clone <YOUR_GITHUB_REPO_URL>
   cd Noman_Pepar_Workspace
   ```
2. Open the folder in **Antigravity / VS Code / Cursor** — `.agents/skills/` will be automatically discovered.
3. To regenerate slides with Python:
   ```bash
   pip install python-pptx pillow
   python3 presentations/scripts/generate_cell_division_class_04.py
   ```
