# Portable LaTeX-to-Word compiler

Project contains the compiler, tests, dependency list, Word formatting template, and matching JMIR citation style. The manuscript stays in its own project: pass its main LaTeX file with `--source`. Generated files go into this folder's `output/` directory by default.

```text
latex-to-word/
  compile_word.py
  requirements.txt
  README.md
  templates/JMIR.docx
  styles/journal-of-medical-internet-research.csl
  tests/
  .venv/          # Local Python environment, created during setup
  output/        # Generated documents, reports, and verification artifacts
```

## Setup and use

Use Python 3.10 or newer and Pandoc 3.8 or newer. From this folder, create an isolated environment:

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

Python environments contain absolute installation paths. After moving to a new location or machine, recreate `.venv` with the setup commands (remove the old `.venv` first). No source-code changes are needed. Python, Pandoc, and Zotero are system dependencies, not bundled applications.

Put Pandoc on `PATH`, beside the chosen Python executable, or set `PANDOC` to its executable path. Zotero must be open, with its local API and the existing Better BibTeX citation-key integration available. The compiler never enables these or changes Zotero settings.

```sh
.venv/bin/python compile_word.py --source /path/to/manuscript/00_main.tex --check
.venv/bin/python compile_word.py --source /path/to/manuscript/00_main.tex
```

The first command checks sources, images, the Word template, the CSL style, and every citation key without writing output. The second generates and validates the document. A sibling `.build.json` report records counts, citation links, hashes, and validation results. Generated output and the virtual environment are ignored by Git.

Options:

| Option | Meaning | Default |
| --- | --- | --- |
| `--source` | Main LaTeX file containing the manuscript | Required |
| `--template` | Word formatting and Zotero settings reference | Bundled `templates/JMIR.docx` |
| `--output` | Generated Word file | `output/<source-stem>.docx` inside this folder |
| `--pandoc` | Pandoc executable | `PANDOC`, then `PATH`, then beside Python |
| `--csl` | Existing CSL file matching the template's Zotero style ID | Bundled `styles/<style-id>.csl`, then `~/Zotero/styles/<style-id>.csl` |
| `--check` | Read-only preflight; no document generated | Off |

The defaults work from any working directory and follow the compiler when it moves. Relative option values resolve from the directory in which the command is invoked. Output cannot replace the template. For example, from elsewhere:

```sh
/path/to/latex-to-word/.venv/bin/python /path/to/latex-to-word/compile_word.py \
  --source /path/to/manuscript/00_main.tex
```

The template is a Word document that supplies styles, page settings, font/theme definitions, Zotero preferences, and the layout. The bundled JMIR template contains only layout placeholders and the “Original Paper” line. Table and caption formatting live in reusable styles. Pass `--template` to use another Word document set up the same way, and `--csl` for a different matching citation style when needed.

## Template layout

The template says where each part of the manuscript goes with placeholder paragraphs. Each placeholder paragraph's style and paragraph formatting (alignment, spacing, page break before, and so on) are applied to every paragraph placed through it; character formatting comes from the style only. Text around the placeholder frames the content, and `{{n}}` stands for the section number.

| Placeholder | Placed content | Required when the manuscript has |
| --- | --- | --- |
| `{{title}}` | Title | `\title` |
| `{{authors}}` | One paragraph per author | `\author` |
| `{{affiliations}}` | One paragraph per affiliation | LLNCS `\institute` |
| `{{abstract}}` | The word “Abstract”, followed by the abstract | an `abstract` environment |
| `{{section}}`, `{{subsection}}`, `{{subsubsection}}` | Section headings | headings at that level |
| `{{appendix}}` | Top-level sections after `\appendix`; their subsections use `{{subsection}}`/`{{subsubsection}}` | an appendix |
| `{{references}}` | The word “References”, followed by the bibliography | always |

Sections are counted as in a LaTeX article: 1, 2.1, 3.2.1, restarting after `\appendix`. A heading shows its number only if its placeholder contains `{{n}}`, and `\ref` to a section resolves only then. `{{n}}` and `{{n:1}}` number with digits, `{{n:A}}` and `{{n:a}}` with letters; on `{{section}}` and `{{appendix}}` this sets the format of the first part of every number below it (`{{n:A}} {{appendix}}` gives A, A.1, …). Starred sections show their title only. Headings below `\subsubsection` become bold run-in text. Word's own list numbering in heading styles is switched off, because Pandoc does not carry the list definitions; use `{{n}}` instead.

Front-matter paragraphs without placeholders, placed before the first section placeholder, are copied verbatim in their position (for example “Original Paper” below the title). All other text in the template is ignored, so it can hold sample content. Unknown or duplicate placeholders, a missing placeholder that the manuscript needs, and a template without placeholders stop the build.

```text
JMIR (bundled)                                   LaTeX-article style
[Heading 1]  {{title}}                           [Title]      {{title}}
[Heading 2]  Original Paper                      [Normal]     {{authors}}
[Normal]     {{authors}}                         [Normal]     {{affiliations}}
[Normal]     {{affiliations}}                    [Heading 1]  {{abstract}}
[Heading 2, page break before]  {{abstract}}     [Heading 1]  {{n}} {{section}}
[Heading 2]  {{section}}                         [Heading 2]  {{n}} {{subsection}}
[Heading 3]  {{subsection}}                      [Heading 3]  {{n}} {{subsubsection}}
[Heading 4]  {{subsubsection}}                   [Heading 1]  {{references}}
[Heading 2]  {{references}}                      [Heading 1]  {{n:A}} {{appendix}}
[Heading 2]  Multimedia Appendix {{n:1}}. {{appendix}}
```

## Content and formatting

LaTeX is the content source. Author names, keywords, declarations, placeholders, and section order come from LaTeX. Word-only additions are not copied. The full appendix follows the references in the same document. Headings, front matter and appendix numbering follow the template layout (above).

LLNCS author declarations retain the declared author order and degrees, superscript affiliation numbers (`\inst`), clickable ORCID IDs (`\orcidID`), and author footnotes (`\thanks`). Institutions from `\institute`, separated by `\and`, appear as numbered affiliations below the authors. The abstract starts on a new page after the author and affiliation list. Commented sample authors and abbreviated running-head names are not included.

The compiler retains the template's styles, theme, page size and margins. It places the title, front matter and headings as the template layout specifies, keeps source tables editable, applies the reference table style to source-derived column widths, and fits figures to the text width. Figures are found relative to the main file or in the folders named by `\graphicspath`. If the template has Word's Caption style but not Pandoc's caption styles, captions use Caption. PDF figures are rendered at 600 dpi in temporary build files; original assets are untouched. Mathematics becomes editable Word equations. Table and figure references remain internal hyperlinks.

Layout-only LaTeX commands are ignored. In particular, boxes such as `\makebox` and `\resizebox` are unwrapped while preserving their contents. This is a compiler for this manuscript's LaTeX conventions, not a complete TeX engine. Unsupported content-bearing commands fail visibly rather than disappearing. Page breaks can differ from the reference document as text changes.

Each build replaces the generated Word file. Manual edits in generated Word files are not merged back into LaTeX. Sources, `references.bib`, and the template are not modified. A failed conversion or validation retains the last successful Word file.

## Zotero behavior and acceptance check

All library requests are read-only GETs to `127.0.0.1:23119`. Exact citation keys are resolved in group `aimi-llm` (`5808658`) before the personal library. Ambiguous keys, missing records, and failed requests stop the build. There is no web lookup, library write, API setup, or offline fallback.

`\cite{key}`, `\citep{key}` and their grouped forms become native Zotero Word fields with current item metadata and library links. `\citet{key}` (one key) becomes the author text followed by a Zotero field with the author suppressed, e.g. “Smith et al. (2020)”; the author text comes from the citation style, or for numeric styles from the item's authors (“Smith”, “Smith and Lee”, “Smith et al.”). References are contained in one native Zotero bibliography field. Each generated document receives its own Zotero session ID; the template's citation style and other preferences are retained. Optional locators, citation affixes, and `\citet` with several keys are currently rejected.

Automated validation checks XML, package links, field boundaries, citation coverage, unique citation IDs, reference counts, preserved styles/page settings, figures, tables, equations, and internal cross-references. It does not prove that the installed Word plugin works. To check that final integration:

1. Open a copy of the generated document in Microsoft Word with Zotero running.
2. Use Zotero **Refresh**. Check numbering, bibliography, and the JMIR style.
3. Click inside a citation and use **Add/Edit Citation**. Confirm the cited library items are recognized, then cancel without changing them.
4. Review the abstract, wide table, figures, references, and appendix visually.

Word/Zotero may normalize journal abbreviations or other rendered citation details on Refresh; Pandoc's CSL rendering provides the initial visible result. Never use **Unlink Citations** if you want to retain Zotero editing.

## Tests

```sh
.venv/bin/python -m unittest discover -s tests -v
```

Tests use a fake read-only Zotero client and do not access the library. The Word integration tests require Pandoc and the bundled template and JMIR CSL style; they skip explicitly if these are missing. They cover relocation to a directory with spaces and an external manuscript, citation reordering, grouping, repetition and additions, appendix preservation, failures without replacing output, read-only preflight, exact-key resolution, group-first lookup, pagination, missing assets, and broken references.
