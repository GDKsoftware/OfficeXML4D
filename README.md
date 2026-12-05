# Office4D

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
| PowerPoint | .pptx | Text, shapes, tables, pictures, notes, sections | Yes (basic) |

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

### Reading Word Document Structure

`Body` lists the paragraphs and tables of a document in document order. The paragraphs inside table cells belong to their table: they are not in `Body` or `Paragraphs`, and their text is in the cells.

Every paragraph knows its style and outline level. The outline level comes from `w:outlineLvl` on the paragraph or its style chain (`basedOn`), and otherwise from the built-in heading style the paragraph uses. Style ids differ per Word language (a Dutch Word writes `Kop1` where an English Word writes `Heading1`), but the outline level does not: 0 is a level 1 heading, 1 a level 2 heading, -1 body text.

List paragraphs report their kind through `word/numbering.xml`: a `bullet` number format is `TListStyle.Bullet`, any other format `TListStyle.Numbered`. `ListLevel` is the list's `ilvl`. A run that holds a picture has `HasImage`, with the bytes, the extension and the size in EMU in `Image`.

```pascal
uses
  Office4D.Word;

begin
  var Doc := TWordDocumentFactory.CreateDocument;
  Doc.LoadFromFile('book.docx');

  for var Item in Doc.Body do
  begin
    case Item.Kind of
      TWordBodyItemKind.Paragraph:
        begin
          var Para := Item.Paragraph;
          if Para.OutlineLevel = 0 then
            WriteLn('# ' + Para.Text)
          else if Para.ListStyle = TListStyle.Bullet then
            WriteLn('- ' + Para.Text)
          else
            WriteLn(Para.Text);
        end;
      TWordBodyItemKind.Table:
        WriteLn(Format('Table of %d rows', [Item.Table.RowCount]));
    end;
  end;
end;
```

To write headings, set `StyleId` to `TWordStyleId.Heading1`, `Heading2` or `Heading3`. The writer then adds a `styles.xml` that defines Normal and the three heading styles with their outline levels.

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
- Bullet and numbered lists, read through `numbering.xml`
- Tables, read in document order next to the paragraphs (`Body`)
- Paragraph styles and outline levels through `styles.xml`, in any Word language
- Inline pictures, read with their bytes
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
- Cell notes (legacy comments, plain text)
- Shared strings optimization
- Metadata (author, title, dates)

## PowerPoint Features

- Creating presentations with multiple slides
- Slide titles and body text with paragraphs
- Bullet lists with indent levels
- Run formatting: bold, italic, underline, font name, size, color
- Reading text back from presentations (title, paragraphs, formatting)
- Shapes in reading order, with grouped shapes mapped to slide coordinates
- Table text, pictures with their bytes and position, speaker notes
- Sections and slide size
- Text boxes and pictures at an explicit position when writing
- Layout, master and theme inheritance: placeholder positions, text size, colour, font, alignment and bullets, scheme colours through the colour map, backgrounds and master graphics
- A slide as a 1920 x 1080 HTML page (`TPowerPointSlideHtml`)
- Metadata (author, title, dates)

```pascal
uses Office4D.PowerPoint;

var Presentation := TPowerPointPresentationFactory.CreatePresentation;
var Slide := Presentation.AddSlide('Quarterly Report');
var Bullet := Slide.AddParagraph('Revenue up 12%');
Bullet.Bullet := True;
Presentation.SaveToFile('report.pptx');
```

### Reading Slides

`Shapes` lists every shape of a slide in reading order: the order of the shape tree, which is what PowerPoint's Reading Order pane shows and a screen reader follows. The shapes of a group stand in the group's place, with their bounds mapped through the group transform to slide coordinates. Bounds are in EMU (914400 per inch). A placeholder that takes its position from the slide layout has `HasGeometry = False` and `HasBounds = True`; its `Bounds` are those of the layout placeholder with the same `idx` (else the same type), or else of the master placeholder of its type.

What a shape is shown with is resolved through the slide layout, the slide master and the theme, as PowerPoint does. `Shape.Format` gives the fill, outline, geometry, rotation, text anchor and insets, including `p:style` references into the theme. `Paragraph.Format` gives alignment, indents, spacing and the bullet or number, and `Run.Style` the size, colour, font, bold, italic, underline and capitals, inherited through the shape's list style, the layout and master placeholders and the master text styles. Scheme colours go through the colour map (`p:clrMap`, overridden per layout or slide) and the theme, with tints, shades and luminance changes applied. `Slide.Background` is the slide's own background or the layout's or the master's, and `Slide.InheritedShapes` holds the master and layout graphics that show behind the slide. Tables carry their cells with fill, borders and text formatting from the table style. A run's own properties (`FontSize`, `FontColor`, ...) still hold only what the file states for that run. A line break inside a paragraph (`a:br`, Shift+Enter in PowerPoint) is read as a line break in the text. Saving a presentation writes each slide's title and body plus the shapes added with `AddTextBox` and `AddPicture`; shapes that were read are not written a second time.

```pascal
uses
  Office4D.PowerPoint;

begin
  var Deck := TPowerPointPresentationFactory.CreatePresentation;
  Deck.LoadFromFile('talk.pptx');

  for var SectionIndex := 0 to Deck.SectionCount - 1 do
    WriteLn(Format('%s starts at slide %d', [Deck.Sections[SectionIndex].Name,
                                             Deck.Sections[SectionIndex].FirstSlideIndex + 1]));

  var Slide := Deck.Slides[0];
  for var ShapeIndex := 0 to Slide.ShapeCount - 1 do
  begin
    var Shape := Slide.Shapes[ShapeIndex];
    case Shape.Kind of
      TPowerPointShapeKind.Text: WriteLn(Shape.Text);
      TPowerPointShapeKind.Table: WriteLn(Shape.Table.CellText[0, 0]);
      TPowerPointShapeKind.Picture: TFile.WriteAllBytes('picture.' + Shape.Picture.Extension, Shape.Picture.Data);
    end;
  end;
  WriteLn('Notes: ' + Slide.Notes);
end;
```

### Rendering a Slide as HTML

`TPowerPointSlideHtml.Render` turns a slide into a self-contained HTML document of 1920 x 1080 pixels, which a headless browser can turn into an image. The slide is scaled to fit and centred, so a 4:3 slide gets bars left and right. The page shows the background (colour, gradient or picture, duotone included), the master and layout graphics and every shape at its own or inherited position: text with its resolved formatting and bullets, shapes with fill, outline, rotation and basic geometry, lines, cropped pictures as data URIs and tables as HTML tables. A colour reaches the page only as six hex digits and a font name only when it holds letters, digits, spaces, hyphens and underscores. Charts, SmartArt diagrams, other objects and pictures in formats a browser cannot show (EMF, WMF) become placeholder boxes; the overload with `out Warnings` lists them.

```pascal
uses
  Office4D.PowerPoint,
  Office4D.PowerPoint.SlideHtml;

var Warnings: TArray<TPowerPointSlideHtmlWarning>;
TFile.WriteAllText('slide1.html', TPowerPointSlideHtml.Render(Deck, 0, Warnings), TEncoding.UTF8);
for var Warning in Warnings do
  WriteLn(Warning.Detail);
```

`Tests/Review/review-slides.ps1` renders every sample deck in `Tests/Samples/PowerPoint` and puts each slide's HTML screenshot (Playwright) next to PowerPoint's own export (`Slide.Export`) in `Tests/out/index.html`, for review by eye. It needs PowerPoint, Node.js and Playwright's Chromium.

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
