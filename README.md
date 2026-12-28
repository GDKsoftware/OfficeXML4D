# OfficeXML4D

<img src="logo.png" align="right" width="128" alt="OfficeXML4D logo"/>

[![Release](https://img.shields.io/github/v/release/GDKsoftware/OfficeXML4D?color=002151)](https://github.com/GDKsoftware/OfficeXML4D/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-65BA13)](LICENSE)
![Delphi](https://img.shields.io/badge/Delphi-10.3%20--%2013-002151)
![Platforms](https://img.shields.io/badge/platforms-Win32%20%7C%20Win64%20%7C%20Linux64-65BA13)

Pure Delphi library for reading and writing Microsoft Office Open XML documents (.docx, .xlsx, .pptx).

## Features

- **No external dependencies** - Uses only Delphi built-in units (System.Zip, Xml.XMLDoc)
- **Full read/write support** - Create new documents or modify existing ones
- **Interface-based API** - Clean, testable design
- **Rich formatting** - Bold, italic, underline, fonts, colors, alignment, hyperlinks, lists, tables
- **Cell styling** - Background colors, number formats, formulas, column widths, merged cells

## Supported Formats

| Format | Extension | Read | Write |
|--------|-----------|------|-------|
| Word | .docx | Yes | Yes |
| Excel | .xlsx | Yes | Yes |
| PowerPoint | .pptx | Text extraction | Yes (basic) |

## Installation

1. Clone the repository
2. Add `Source` folder and subfolders to your Delphi library path
3. Add units to your uses clause

## Usage

### Reading Word Documents

```pascal
uses
  Office4D.Word;

var
  Doc: IWordDocument;
begin
  Doc := TWordDocumentFactory.CreateDocument;
  Doc.LoadFromFile('report.docx');

  // Get plain text
  Memo1.Text := Doc.Text;

  // Get metadata
  ShowMessage('Author: ' + Doc.Metadata.Author);
  ShowMessage('Title: ' + Doc.Metadata.Title);

  // Access paragraphs
  for var I := 0 to Doc.ParagraphCount - 1 do
    WriteLn(Doc.Paragraphs[I].Text);
end;
```

### Reading Images from Word Documents

Images embedded in the body (DrawingML `w:drawing` pictures and legacy VML `v:imagedata`) are read on load. A run that holds an image has `HasImage = True` and exposes it through `Image`; the document lists every image in document order, body paragraphs and paragraphs inside table cells included:

```pascal
uses
  System.IOUtils,
  Office4D.Word;

var
  Doc: IWordDocument;
begin
  Doc := TWordDocumentFactory.CreateDocument;
  Doc.LoadFromFile('bugreport.docx');

  for var I := 0 to Doc.ImageCount - 1 do
  begin
    var Image := Doc.Images[I];
    // Image.PartName  - part in the package, e.g. 'word/media/image1.png'
    // Image.Extension - lower case, without the dot, e.g. 'png', 'jpeg', 'emf'
    // Image.Data      - the bytes of the part, unchanged
    // Image.Width/Height - size in EMU (914400 per inch) from wp:extent or the VML shape style, 0 when unknown
    TFile.WriteAllBytes(Format('image%d.%s', [I + 1, Image.Extension]), Image.Data);
  end;
end;
```

Every format is returned as it is stored (png, jpeg, gif, emf, wmf, ...); filtering is up to the caller. Images that cannot be read are skipped without an exception: external (linked) images, relationships of another type, unknown relationship ids and missing parts. Images in headers and footers are not read. `PartName` comes from the document, so derive file names from the index or sanitize it before using it as a path. An image added with `AddImage` is listed too, with an empty `PartName`. Saving a loaded document writes each image once again, so images survive a load and save.

### Limits for Untrusted Input

A document, workbook or presentation reads with default limits, which bound how much a file may unpack into:

| Limit | Default | Exceeding it raises |
|-------|---------|---------------------|
| `MaxPartSize`, uncompressed size of one part | 512 MB | `EPartTooLarge` |
| `MaxPackageSize`, uncompressed size of all parts read during one load | 2 GB | `EPackageTooLarge` |
| `MaxNestingDepth`, paragraphs or `mc:AlternateContent` inside each other | 64 | `ENestingTooDeep` |
| `MaxSheetCount`, sheets in a workbook | 10,000 | `ETooManySheets` |

All four exceptions descend from `EPackageLimitExceeded`. The defaults are far above what Word, Excel and PowerPoint files hold in practice, so they do not promise that a file fits in memory. A part is held as bytes and as a UTF-16 string while it is read, and a reader makes further copies of what it parses: a 32-bit process runs out of memory far below the defaults, and a 64-bit process can too. When documents come from an untrusted source, set lower limits that fit your application and its memory before loading:

```pascal
uses
  Office4D.Errors,
  Office4D.Package.ReadLimits,
  Office4D.Word;

var
  Doc: IWordDocument;
begin
  Doc := TWordDocumentFactory.CreateDocument;
  // At most 20 MB per part and 100 MB in total, uncompressed. 0 means no limit.
  Doc.ReadLimits := TPackageReadLimits.Create(20 * 1024 * 1024, 100 * 1024 * 1024);
  try
    Doc.LoadFromStream(UploadedStream);
  except
    on E: EPackageLimitExceeded do
      RejectUpload(E.Message);
  end;
end;
```

`IExcelWorkbook` and `IPowerPointPresentation` have the same `ReadLimits` property. `MaxPartSize` limits every part that is read; `MaxPackageSize` limits the sum of all bytes read from one package during one load. Both are checked against the size the zip central directory declares before a part is unpacked, and again while it is decompressed, because a header can lie. A zip64 entry declares its size in an extra field; such a part is checked while it is decompressed.

To read a document that is larger than the defaults allow, raise the limits, or switch the size limits off for a document from a source you trust:

```pascal
// Higher limits: 2 GB per part, 8 GB in total.
Workbook.ReadLimits := TPackageReadLimits.Create(Int64(2) * 1024 * 1024 * 1024, Int64(8) * 1024 * 1024 * 1024);

// No size limits. The nesting depth and the sheet count keep their defaults.
Workbook.ReadLimits := TPackageReadLimits.Unlimited;

// The defaults, with room for more sheets.
var Limits := TPackageReadLimits.Default;
Limits.MaxSheetCount := 50000;
Workbook.ReadLimits := Limits;

// Back to the defaults.
Workbook.ReadLimits := TPackageReadLimits.Default;
```

Three more bounds apply while a document is read:

- **Nesting depth.** A paragraph inside other paragraphs (through text boxes) and an `mc:AlternateContent` inside others may sit at most 64 levels deep. A document that goes deeper raises `ENestingTooDeep`, also a descendant of `EPackageLimitExceeded`. This bound always applies, also with `TPackageReadLimits.Unlimited`. Pass a third argument to choose your own depth: `TPackageReadLimits.Create(MaxPartSize, MaxPackageSize, MaxNestingDepth)`; 0 selects the default of 64. A reader descends one call per level, so a depth far above the default costs stack space.
- **Shared formulas.** A shared formula is stored once in the file and written out for every cell that uses it. The characters of those written-out formulas count toward `MaxPackageSize`, so a sheet cannot grow far beyond the size of its parts. With a `MaxPackageSize` of 0 they are not counted.
- **Column widths.** A column width for a range of columns, from a file or from `SetColumnRangeWidth`, is kept as one range and cut off at the 16,384 columns a sheet has (`TExcelSheet.MaxColumnCount`). `TExcelSheet.ColumnWidths` holds these ranges; saving writes one `col` element per range.

When writing, text is escaped and characters that XML 1.0 cannot carry (control characters other than tab, line feed and carriage return, and unpaired surrogates) are left out, so a value cannot add markup to a saved part. The extension of an image keeps only letters and digits, in lower case; an extension without any becomes `bin`.

### Creating Word Documents

```pascal
uses
  Office4D.Word;

var
  Doc: IWordDocument;
  Para: IWordParagraph;
  Run: IWordRun;
begin
  Doc := TWordDocumentFactory.CreateDocument;

  // Page settings
  Doc.PageOrientation := TPageOrientation.Portrait;
  Doc.PageMargins := TPageMargins.Create(1440, 1440, 1440, 1440); // 1 inch

  // Header and footer
  Doc.Header.Text := 'Document Header';
  Doc.Footer.Text := 'Page 1';

  // Add formatted paragraph
  Para := Doc.AddParagraph;
  Run := Para.AddRun('Bold text');
  Run.Bold := True;
  Para.AddRun(' and ');
  Run := Para.AddRun('italic text');
  Run.Italic := True;

  // Font formatting
  Para := Doc.AddParagraph;
  Run := Para.AddRun('Custom Font');
  Run.FontName := 'Arial';
  Run.FontSize := 24;  // half-points (24 = 12pt)
  Run.FontColor := 'FF0000';  // Red

  // Paragraph alignment
  Para := Doc.AddParagraph;
  Para.Alignment := TParagraphAlignment.Center;
  Para.AddRun('Centered text');

  // Add hyperlink
  Para := Doc.AddParagraph;
  Run := Para.AddRun('Click here');
  Run.Hyperlink := 'https://example.com';
  Run.Underline := True;

  // Add bullet list
  Para := Doc.AddParagraph;
  Para.ListStyle := TListStyle.Bullet;
  Para.AddRun('First item');

  Para := Doc.AddParagraph;
  Para.ListStyle := TListStyle.Bullet;
  Para.AddRun('Second item');

  // Add table
  var Table := Doc.AddTable(3, 2);
  Table.Cells[0, 0].Text := 'Header 1';
  Table.Cells[0, 1].Text := 'Header 2';
  Table.Cells[1, 0].Text := 'Data 1';
  Table.Cells[1, 1].Text := 'Data 2';

  Doc.SaveToFile('output.docx');
end;
```

### Reading Excel Workbooks

```pascal
uses
  Office4D.Excel;

var
  Workbook: IExcelWorkbook;
  Sheet: IExcelSheet;
begin
  Workbook := TExcelWorkbookFactory.Create;
  Workbook.LoadFromFile('data.xlsx');

  // Access sheets
  for var I := 0 to Workbook.SheetCount - 1 do
  begin
    Sheet := Workbook.Sheets[I];
    WriteLn('Sheet: ' + Sheet.Name);
  end;

  // Get sheet by name
  Sheet := Workbook.SheetByName('Sheet1');

  // Read cell values
  WriteLn(Sheet.Cell['A1'].AsString);
  WriteLn(FloatToStr(Sheet.Cell['B1'].AsFloat));
  WriteLn(BoolToStr(Sheet.Cell['C1'].AsBoolean, True));
  WriteLn(DateTimeToStr(Sheet.Cell['D1'].AsDateTime));

  // Check for formula
  if Sheet.Cell['E1'].HasFormula then
    WriteLn('Formula: ' + Sheet.Cell['E1'].Formula);

  // Walk a sheet of unknown size. LastRow and LastColumn are 1-based and 0 for an
  // empty sheet; UsedRange is the enclosing A1-style range, for example 'B2:D10'.
  WriteLn('Used range: ' + Sheet.UsedRange);
  for var Row := 1 to Sheet.LastRow do
    WriteLn(Sheet.Cell['A' + IntToStr(Row)].AsString);
end;
```

### Creating Excel Workbooks

```pascal
uses
  Office4D.Excel;

var
  Workbook: IExcelWorkbook;
  Sheet: IExcelSheet;
begin
  Workbook := TExcelWorkbookFactory.Create;

  // Add sheet
  Sheet := Workbook.AddSheet('Products');

  // Header row with styling
  Sheet.Cell['A1'].AsString := 'Product';
  Sheet.Cell['A1'].Bold := True;
  Sheet.Cell['A1'].BackgroundColor := $4472C4; // Blue

  Sheet.Cell['B1'].AsString := 'Price';
  Sheet.Cell['B1'].Bold := True;
  Sheet.Cell['B1'].BackgroundColor := $4472C4;

  // Data rows
  Sheet.Cell['A2'].AsString := 'Laptop';
  Sheet.Cell['B2'].AsFloat := 999.00;
  Sheet.Cell['B2'].NumberFormat := '"$"#,##0.00';

  Sheet.Cell['A3'].AsString := 'Mouse';
  Sheet.Cell['B3'].AsFloat := 29.95;
  Sheet.Cell['B3'].NumberFormat := '"$"#,##0.00';

  // Formula with cached value
  Sheet.Cell['B4'].SetFormula('SUM(B2:B3)', 1028.95);
  Sheet.Cell['B4'].Bold := True;
  Sheet.Cell['B4'].NumberFormat := '"$"#,##0.00';

  // The library does not evaluate formulas. By default a workbook with formulas
  // asks Excel to recalculate on load, so the cached values above are never
  // shown stale - but Excel then prompts to save on close, even if nothing was
  // edited. Disable this to keep the cached values exactly as written:
  Workbook.RecalculateOnLoad := False;

  // Replace a formula's cached value, or drop it so the formula is written
  // without one. Both raise EExcelWorkbookException on a cell without a formula.
  Sheet.Cell['B4'].SetCachedValue(1028.95);
  Sheet.Cell['B4'].ClearCachedValue;
  if not Sheet.Cell['B4'].HasCachedValue then
    WriteLn('B4 has no cached value');

  // A formula can also be set without a cached value
  Sheet.Cell['B5'].SetFormula('B4*1.21');

  // A cached value can be a number, text, a boolean or an error. The caller
  // supplies a result of the type the formula returns; the library checks
  // neither the type nor the error code. CachedValueType tells which kind a cell
  // holds, and so through which property to read it.
  Sheet.Cell['B6'].SetFormula('UPPER(A1)', 'WIDGET');
  Sheet.Cell['B7'].SetFormula('B4>1000', True);
  Sheet.Cell['B8'].SetFormula('VLOOKUP(A9,A1:B3,2,FALSE)');
  Sheet.Cell['B8'].SetCachedError('#N/A');
  if Sheet.Cell['B6'].CachedValueType = TExcelCachedValueType.Text then
    WriteLn('B6 shows ', Sheet.Cell['B6'].AsString);

  // Drop the cached values of every formula on a sheet, or in the workbook
  Sheet.ClearCachedValues;
  Workbook.ClearCachedValues;

  // Boolean and DateTime
  Sheet.Cell['C2'].AsBoolean := True;
  Sheet.Cell['D2'].AsDateTime := Now;

  // Column widths
  Sheet.SetColumnWidth('A', 20);
  Sheet.SetColumnWidth('B', 15);

  // Merged cells
  Sheet.Cell['E1'].AsString := 'Merged Header';
  Sheet.MergeCells('E1:G1');

  // Page setup for printing: orientation, margins in inches (left, right, top,
  // bottom, header, footer) and fitting all columns on one page width
  Sheet.PageOrientation := TExcelPageOrientation.Landscape;
  Sheet.PageMargins := TExcelPageMargins.Create(0.25, 0.25, 0.75, 0.75, 0.3, 0.3);
  Sheet.FitToPageWidth := True;

  // Font, border and cell styling
  Sheet.Cell['A4'].AsString := 'Computer';
  Sheet.Cell['A4'].Italic := True;
  Sheet.Cell['A4'].FontStyle := Sheet.Cell['A4'].FontStyle + [TExcelFontStyle.Strikeout];
  Sheet.Cell['A4'].BorderStyle[AllBorderSides] := TExcelBorderStyle.Thin;
  Sheet.Cell['B5'].AsFloat := -999.00;
  Sheet.Cell['B5'].FontColor := $FF0000;
  Sheet.Cell['B5'].NumberFormat := '"$"#,##0.00';
  Sheet.Cell['B5'].BorderColor[[TExcelBorderSide.Bottom, TExcelBorderSide.Top]] := $00FF00;
  Sheet.Cell['B5'].BorderStyle[[TExcelBorderSide.Top]] := TExcelBorderStyle.Medium;
  Sheet.Cell['B5'].BorderStyle[[TExcelBorderSide.Bottom]] := TExcelBorderStyle.Double;

  Workbook.SaveToFile('output.xlsx');
end;
```

`NumberFormat` takes the format code as Excel stores it in the file, in the invariant notation: `.` is the decimal separator and `,` the thousands separator, whatever the locale of the machine. Excel shows the code in the user's regional settings, so `#,##0.00` appears as `#.##0,00` in a German or Dutch Excel. Don't write the local form; `#.#` means one optional decimal, and a whole number then shows as `300.`.

### Editing Sheets, Columns and Rows

```pascal
uses
  Office4D.Excel;

var
  Workbook: IExcelWorkbook;
  Sheet: IExcelSheet;
begin
  Workbook := TExcelWorkbookFactory.Create;
  Workbook.LoadFromFile('report.xlsx');

  // Remove a whole sheet (by index or by name)
  Workbook.RemoveSheetByName('Scratch');

  Sheet := Workbook.SheetByName('Data');

  // Clear a column or row: removes cell contents and styling, but leaves the
  // structure (column widths, row heights, merged ranges) in place.
  Sheet.ClearColumn('D');
  Sheet.ClearRow(5);

  // Delete a column or row: everything past it shifts back by one. Column widths,
  // row heights, merged ranges and frozen panes move with it, and every formula
  // reference is rewritten (absolute refs and ranges included). A reference to a
  // deleted line becomes #REF!, exactly as Excel does.
  Sheet.DeleteColumn('C');
  Sheet.DeleteRow(2);

  Workbook.SaveToFile('report.xlsx');
end;
```

### Cell Notes

Attach a plain-text note (a legacy cell comment) to any cell:

```pascal
uses
  Office4D.Excel;

var
  Workbook: IExcelWorkbook;
  Sheet: IExcelSheet;
begin
  Workbook := TExcelWorkbookFactory.Create;
  Sheet := Workbook.AddSheet('Data');

  Sheet.Cell['B2'].AsFloat := 1234.50;
  Sheet.Note['B2'] := 'Please double-check this figure';

  // Read a note back (empty string if the cell has none)
  WriteLn(Sheet.Note['B2']);

  // Clear a note by assigning an empty string
  Sheet.Note['B2'] := '';

  Workbook.SaveToFile('output.xlsx');
end;
```

Notes move with the cell when columns or rows are deleted, and are cleared along with the column or row.

### Stream Support

Both Word and Excel support stream-based I/O:

```pascal
var
  Stream: TMemoryStream;
begin
  Stream := TMemoryStream.Create;
  try
    // Save to stream
    Doc.SaveToStream(Stream);

    // Load from stream
    Stream.Position := 0;
    Doc.LoadFromStream(Stream);
  finally
    Stream.Free;
  end;
end;
```

## Building

```batch
build.bat
```

This builds the test suite for Win32 and Win64 and runs it on both. From a RAD Studio command prompt it uses the Delphi of that prompt, otherwise the newest RAD Studio installed. The packages for each Delphi version are in `packages\`.

## Project Structure

```
Source/
  Core/        - ZIP package handling, relationships, types
  Common/      - Metadata, shared interfaces
  Word/        - Word document implementation
  Excel/       - Excel workbook implementation
  PowerPoint/  - PowerPoint presentation implementation
Tests/
  Source/      - DUnitX test suite
  Samples/     - Sample documents for testing
Examples/      - Demo application
```

## Word Features

- Paragraphs with multiple runs
- Text formatting: bold, italic, underline
- Font formatting: name, size, color
- Paragraph alignment: left, center, right, justify
- Hyperlinks
- Bullet and numbered lists
- Tables
- Images: written with `AddImage`, read from DrawingML and VML pictures in document order
- Headers and footers
- Page orientation and margins
- Metadata (author, title, dates)

## Excel Features

- Multiple worksheets
- Sheet visibility (visible, hidden, very hidden)
- Add and remove sheets
- Clear a column or row (contents only, structure preserved)
- Delete a column or row with reflow and formula-reference rewriting (#REF! on deleted lines)
- Cell data types: string, number, boolean, datetime
- Cell styling: background color, border style, border color
- Text formatting: bold, italic, underline, strikeout
- Number formats (currency, percentage, custom)
- Formulas with cached values (optional recalculation on load via `RecalculateOnLoad`)
- Set or clear a formula's cached value per cell, sheet or workbook; a cached value can be a number, text, a boolean or an error
- Used range of a sheet (`LastRow`, `LastColumn`, `UsedRange`)
- Column widths
- Merged cells
- Freeze panes
- Page setup: orientation, margins, fit to page width
- Cell notes (legacy comments, plain text)
- Shared strings optimization
- Metadata (author, title, dates)

## PowerPoint Features

- Creating presentations with multiple slides
- Slide titles and body text with paragraphs
- Bullet lists with indent levels
- Run formatting: bold, italic, underline, font name, size, color
- Reading text back from presentations (title, paragraphs, formatting)
- Metadata (author, title, dates)

```pascal
uses Office4D.PowerPoint;

var Presentation := TPowerPointPresentationFactory.CreatePresentation;
var Slide := Presentation.AddSlide('Quarterly Report');
var Bullet := Slide.AddParagraph('Revenue up 12%');
Bullet.Bullet := True;
Presentation.SaveToFile('report.pptx');
```

## Requirements

- Delphi 10.3 Rio or later (for inline variable declarations)
- No additional components or libraries required

## License

MIT License - see [LICENSE](LICENSE) file

## Contributing

1. Fork the repository
2. Create a feature branch
3. Write tests for new features
4. Submit a pull request

## Commercial Support

This library is MIT licensed and free to use. For companies that depend on it commercially we offer support and maintenance agreements with guaranteed response times, and sponsored development of features you need. Contact us at [gdksoftware.com/contact-us](https://gdksoftware.com/contact-us) or open an issue to get in touch.
