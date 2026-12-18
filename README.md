# Folio

**Write, analyze, and present in VS Code.** Folio opens CSV, TSV, XLSX, DOCX, and PPTX files in editable tabs. Click a cell, paragraph, or slide title to change it. Save with the toolbar or your usual VS Code shortcut.

![Folio Sheets showing a selected range and a chart](docs/sheets.png)

## Install

1. Use VS Code desktop 1.96 or newer.
2. In the Command Palette, run **Extensions: Install from VSIX…** and select `folio.vsix`. To build the package from source, follow the development instructions below.
3. Run **Folio: Open Practice Workbook** to create a local sample file, or open a supported file from Explorer. If a CSV opens as text, choose **Reopen Editor With…** and select **Folio**.

The extension runs on the workspace host. It requires no Microsoft Office installation, account, internet connection, or telemetry service. The application code is MIT licensed.

## Reload or download a copy

- Choose **Reload** in the top bar after another editor or an agent changes the file. Folio asks before discarding unsaved edits. If the new version cannot be opened, the current editor stays open. Reload starts a new undo history.
- Choose **Download** to save a separate copy with your current edits. Pick a different filename and keep the same extension. The original tab stays open and its save status stays the same. For remote workspaces, Folio uses a temporary copy on the workspace host during transfer.

## Try a two-minute exercise

1. In the practice workbook, select **D2** and change the units to **12**. The value in **F2** updates to **336**.
2. Drag from **D2** to **D11**. Read the sum and average in the footer, then choose **Chart**. Use **Analyze** to check the full column for missing and duplicate values.
3. Enter **F26** in the address box, press Enter, and type `=SUM(F2:F25)` into the formula bar. Try changing a quantity and watch the total update.
4. Select a range, choose **Copy as**, and switch between JSON, SQL values, Markdown, Python lists, and tab-separated text.

The **Learn** panel includes short tips for each editor. Use the theme button or **Folio: Choose Theme** for System, Light, Dark, or OLED. OLED uses a true black workspace. Folio keeps presentation and workbook colors independent of the interface theme.

![Folio Learn panel in OLED mode](docs/learn.png)

## Sheets

- Click to edit. Use Enter or Tab to move, drag or Shift-click for a range, and Ctrl/Cmd+F to find a value. Paste a rectangular range from the clipboard.
- Jump directly to a cell such as `B8000000`. Resize columns with their right borders. Pin the first row, sort, or filter the current column. Sorting and filtering affect the view only. The first row stays in place.
- Switch between visible Excel worksheets using the tabs. Folio recalculates supported formulas across sheets and writes the results alongside the formulas. The formula bar shows the expression and a preview of the result.
- **Colors** shows the original workbook palette, including theme tints, indexed colors, cell fills, font colors and borders. Basic numeric, text and blank-cell conditional rules update with cell values. Turn Colors off to use the interface theme for the grid. This only changes the view.
- CSV and TSV values stay literal. Other spreadsheet software may interpret text beginning with `=` as a formula. Review untrusted data before opening it elsewhere. Use **Raw** to open the text editor.

### Formulas in XLSX workbooks

To count matches in a second worksheet, enter `=COUNTIF('Team skills'!$E$2:$E$28,$A5)` in a summary cell such as B5. The range stays fixed. The criterion comes from A5 of the current sheet. Single quotes protect spaces in a sheet name. A literal apostrophe in a sheet name becomes two apostrophes.

- Use `=COUNTIF(D2:D25,">10")`, `=SUMIF(B2:B25,"North",F2:F25)`, or `=IFERROR(ROUND(F2/D2,2),0)`. Both commas and semicolons work as argument separators.
- COUNTIF accepts case-insensitive text, comparisons, and the wildcards `*` and `?`. Use `~` to escape a wildcard.
- For references within this workbook, use the sheet name alone. Folio recognizes an extra `[1]` prefix on a matching local sheet when the workbook declares no external links. It never follows external workbook links.
- Hover over an error or a saved result for an explanation. Unsupported existing formulas retain their original XML and may show the last cached value. Complex formulas, very long chains, and very large ranges have calculation limits.

## Write

Create a file with **Folio: New Document**. Use headings to build an outline, format selected text, align paragraphs, edit simple table cells, or switch to focus mode. Press Enter for a new paragraph and Shift+Enter for a line break.

![Folio Write with the outline and document in light mode](docs/write.png)

## Slides

Start with **Folio: New Presentation**. Click a text box to edit it. Move objects with the top grip and resize them with the corner handle. Add text, rectangles, ellipses, PNGs, or JPEGs. Duplicate and reorder slides. Choose **Present**, navigate with the arrow keys and press Escape to finish.

The editor, thumbnails and presentation view share the slide palette. Folio reads theme fills and outlines, layout and master artwork, grouped objects, text highlights and individual text colors. Editing text keeps existing run formatting where possible. Color controls change the selected object's fill or text color.

![Folio Slides with three editable slides](docs/slides.png)

## Large files

Folio scans delimited files once in a worker, indexes byte offsets for groups of records, and reads the visible cells on demand. The original file stays on disk. Recovery journals store changed values. Saving streams the result to a sibling temporary file before replacing the destination, so allow space for a second copy. Saving work can take as long as copying the file. Folio checks for changes on disk before replacing it.

A local Linux x64 engine benchmark used an 8,000,000-row, 5,000,000,000-byte CSV with five fields per row. It looked up and edited the last row, saved the file, and verified the final record on disk.

| Metric | Measured result |
| --- | ---: |
| Initial index | 36.28 s |
| Last row lookup | 3.03 ms |
| Save | 38.07 s |
| Peak process RSS | 213 MiB |

This is one run on Node 26.13.1, including file generation in peak memory. Results vary with storage, caching and record size. VS Code and the webview use additional memory. Reproduce after building with `npm run benchmark -- 8000000 596`. Point your temporary directory at a filesystem with at least 11 GiB free.

## Compatibility in this preview

**Use a copy for complex Office files.** Folio edits selected parts of an Office archive. Other parts generally pass through. Layout and advanced formatting can differ from Office. This editor is unsuitable for redacting information. Removed objects, slides, notes, or media can remain in the underlying archive.

| Area | Current boundaries |
| --- | --- |
| CSV / TSV | UTF-8 with optional BOM. Comma, tab, pipe, and semicolon detection uses the first record. Quoted delimiters, embedded newlines, escaped quotes, CR, LF and CRLF are supported. Maximum 8 MiB per record and 16,384 fields. |
| Grid | Sort and filter up to 100,000 rows. Range operations up to 100,000 cells across 5,000 rows. Paste up to 50,000 cells. Chart up to 100 rows. Analyze skips the header and bounds memory for duplicate tracking. |
| Office | Editable OOXML files only. Maximum 64 MiB compressed, 128 MiB expanded, 32 MiB per part, and 24 MiB of visible worksheet XML. Export larger sheets to CSV. Encrypted and legacy binary formats are unsupported. |
| Excel | Edits underlying cell values. Number formats, dates, merged cells, table themes, advanced conditional formatting, charts, macros, array formulas and advanced calculation rules have limited or no support. Use a leading apostrophe for literal Excel text. |
| Word | Continuous editing layout. Paragraphs with fields, bookmarks, links, drawings, or other complex content can be read-only. Pagination, headers, footers and tracked revisions are outside this preview. |
| PowerPoint | Master artwork, connectors and basic tables are view-only. Complex gradients, custom geometry, diagrams, theme fonts, animations and effects can differ or be omitted. New images are limited to 2 MB each. |
| Storage | Regular files accessible on the workspace host. VS Code for the web and virtual filesystems are unsupported. Use Save As with the original extension for a copy. |

## Development

Use Node.js 24 or 26 and npm. Run the following in the project directory.

```sh
npm ci
npm run check
npm test
npm run package
```

Press **F5** in VS Code to run an Extension Development Host. The package command produces `folio.vsix`. All runtime libraries are bundled locally. See [CONTRIBUTING.md](CONTRIBUTING.md) for test and architecture notes.

## License

[MIT](LICENSE) © 2026 Folio contributors. See [third-party notices](THIRD_PARTY_NOTICES.md) for bundled components.
