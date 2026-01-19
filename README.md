# Zotero Orphan Finder for Word (VBA)

This repository contains a Microsoft Word VBA macro that identifies **orphaned Zotero citations** in a `.docx` file.

In this context, a Zotero citation is considered **orphaned** if the citation field references one or more Zotero item keys that **do not exist in your current Zotero library**.

The macro avoids guesswork by verifying cited item keys against a **Zotero library export** (Zotero RDF or CSL JSON).

## What it does

- Scans a Word document for Zotero citation fields (`ADDIN ZOTERO_ITEM CSL_CITATION ...`).
- Extracts Zotero item keys from each citation field (works even when a single field contains multiple items, e.g. `14,28,29`).
- Loads your **current** Zotero library export and builds the set of existing item keys.
- Generates a **report document** listing citation fields that contain **missing keys** (orphans), including best-effort titles for missing items when available in embedded field data.

## What it does NOT do

- It does **not** modify your citations or automatically fix anything.
- It cannot detect citations that are no longer Zotero fields (e.g., citations converted to plain text using “Unlink Citations” or similar).

## Requirements

- Microsoft Word on Windows with VBA enabled.
- Zotero desktop client (only needed to export the library).
- A Zotero library export file in **Zotero RDF** (recommended) or **CSL JSON**.

## Usage

### 1) Export your current Zotero library

In Zotero (desktop):

1. `File` → `Export Library…`
2. Choose **Zotero RDF** (recommended) or **CSL JSON**
3. Save the export file (e.g., `MyLibrary.rdf`)

### 2) Import the macro into Word

1. Open your target Word document.
2. Press `Alt + F11` to open the VBA editor.
3. `Insert` → `Module`
4. Paste the contents of `src/ZoteroOrphanFinder.bas` (or paste the module code directly).
5. Close the editor.

### 3) Run the macro

1. Press `Alt + F8`
2. Run: `Zotero_ReportOrphans_ByExport_v2`
3. Select the exported Zotero library file when prompted.
4. A new Word document will be created with the orphan report.

## Output

The report includes, per affected citation field:

- Page number (best-effort)
- Rendered citation text (prefix)
- Missing item keys

## Security notes

- The macro reads Zotero field codes (which may embed citation metadata).
- The macro does not transmit data anywhere; it only runs locally in Word.
- Do not publish or share reports generated from confidential manuscripts without review.

## Troubleshooting

- If the macro reports **no Zotero citation fields**, verify that your citations are still active fields (try clicking a citation and using Zotero → Add/Edit Citation).
- If a citation is plain text (field was unlinked), it cannot be detected as a Zotero field.
- If your export yields **zero keys**, re-export using **Zotero RDF** or **CSL JSON** and try again.

## License

MIT — see `LICENSE`.

## Acknowledgments

Initial implementation drafted with AI assistance and then adapted/validated by the maintainer.

## Maintainer

Fufang YANG
