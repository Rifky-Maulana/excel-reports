# Excel design rules

Every workbook this project makes follows these rules.

## Structure
- One purpose per sheet: Report, Data, Settings (if needed), Tutorial.
- The file opens on the Report sheet. Tutorial is the last tab and the only place with step-by-step text.
- Short, clear sheet names. No empty sheets.
- Column A is a narrow margin (width 2). Content starts at B2.

## Text
- One font everywhere: Calibri (installed with every Office version; Aptos only ships with Microsoft 365).
- Sizes: title 16 bold, section 12 bold, body 11. No italics or underlines except links.
- Labels are short: a word or two, no sentences. No explanation next to buttons or inputs.
- Choices use dropdowns (data validation), not written instructions.

## Colour (max 3 colours plus greys)
| Use | Colour |
|---|---|
| Text | #1F2937 (dark grey) |
| Header row fill, white text | #1F5FBF (blue, same as the website) |
| Input cells | #EFF6FF fill with #1F5FBF text (blue = you can type here) |
| Band on every other row | #F8FAFC |
| Borders | #E5E7EB (light grey), thin, horizontal only |
| Warning | #B91C1C text, always together with a word or ▲▼, never colour alone |

- Report sheets have gridlines turned off. Data sheets use an Excel Table with banded rows.
- Text contrast is at least 4.5:1. Check with Excel's Accessibility Checker before shipping.

## Numbers
- Right-aligned, and the column header is right-aligned too. Text is left-aligned.
- Numbers are stored as numbers with a format code (`#,##0`, `0.0%`), never as text. Excel then shows the
  separators of the user's own language, e.g. 1.234,5 in Indonesian Excel.
- The same number of decimals within a column. Percentages shown as %.
- Totals bold with a single top border.
- Dates in one format (`d mmm yyyy`).

## Layout
- No merged cells. Use "Center Across Selection" instead.
- Freeze the header row. Repeat the header row on every printed page.
- Print setup: landscape, fit all columns on one page width.
- Space between blocks comes from empty rows and column widths, not from filler shapes or borders.
- Input cells are unlocked; the rest of a report sheet is protected without a password, so it cannot break by accident.

## Sources
- Microsoft: Accessibility best practices with Excel spreadsheets
- Financial Edge, Training The Street, Wall Street Prep: model formatting (blue inputs, one font, no merged cells)
- ICAEW Excel Community: user interface and transparency (input shading, one purpose per sheet, guide sheet)
- Excel Dashboards and Reports (Wiley), ch. 2: table design (right-aligned numbers, light borders, gridlines off)
