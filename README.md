# Title Case Headings

This repo contains a Microsoft Word VBA macro and a Python automation script that
convert all document headings to title case according to the Chicago Manual of Style
(CMOS) rule 8.160.

## Description

The VBA macro and Python script automatically apply proper title casing to all
headings in a Word document. They identify headings by built-in heading styles,
outline levels, or "heading" in the style name, then transform the text to
follow CMOS title case conventions.

The macro makes minimal changes by only altering letter case
character-by-character, preserving tracked changes and avoiding wholesale text
replacements. It includes special handling for acronyms, abbreviations, species
names, and proper nouns.

## Note

Because this code uses VBA macros and the Microsoft Word API, it only works on
Microsoft Windows.

## Features

- Processes only paragraphs styled as headings (ignores outline levels)
- Applies CMOS 8.160 title case rules precisely
- Preserves existing formatting and tracked changes
- Handles complex cases like species names (Genus epithet), acronyms, and mixed-case words
- Minimal invasive edits for better revision tracking

## Installation (VBA)

1. Open Microsoft Word.
2. Press `Alt + F11` to open the Visual Basic for Applications (VBA) editor.
3. In the VBA editor, go to `File > Import File...`
4. Select the `title-case-headings.bas` file.
5. Save and close the VBA editor.

## Usage (VBA)

1. Open a Word document containing headings.
2. Press `Alt + F8` to open the macro dialog.
3. Select `ChicagoTitleCaseReviewAndOptionallyApply` and click `Run`.
4. The macro will review headings and apply title case formatting.

## Usage (Python, Word automation)

Install dependencies:
```
pip install pywin32
```

Run:
```
python title_case_headings.py path\\to\\document.docx
```

Options:
- `--from-start` starts at the beginning instead of the cursor.
- `--auto-apply` applies changes without prompts.
- `--visible` shows Word while running.
- `--dry-run` computes changes without modifying or saving the document.
- `--save-as` saves output to a new file path instead of overwriting.
- `--diff-report` writes a plain-text report with current/proposed text for all headings.

## Release scripts

Release commands are thin wrappers around shared scripts stowed from
`~/dotfiles/share/justfile`. Run `just sync-release` in WSL to stow the
`share` package into `~/share` and verify
`~/share/justfile/bin/release-common.{sh,ps1}`.

## Title Case Rules Applied

The macro implements CMOS 8.160 rules including:
- Capitalize first and last words
- Lowercase articles (a, an, the)
- Lowercase short prepositions (at, by, for, etc.)
- Lowercase coordinating conjunctions (and, but, or, etc.)
- Preserve acronyms and abbreviations
- Handle species names appropriately

## License

This project is licensed under the GNU General Public License v3.0.
Copyright (C) 2026 Aarre Laakso.
