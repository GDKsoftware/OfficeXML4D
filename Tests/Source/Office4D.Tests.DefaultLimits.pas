unit Office4D.Tests.DefaultLimits;

interface

uses
  System.SysUtils,
  System.Classes,
  DUnitX.TestFramework,
  Office4D.Excel,
  Office4D.Package.ReadLimits;

type
  /// <summary>
  /// The limits a reader applies when the caller sets none, and how a caller
  /// raises them or switches them off. A part larger than a limit is made by
  /// declaring that size for a small part, so no test unpacks that much.
  /// </summary>
  [TestFixture]
  TDefaultReadLimitsTests = class
  private
    FFile: string;

    procedure WriteWorkbookWithSheets(const SheetCount: Integer);
    function LoadWorkbook(const ReadLimits: TPackageReadLimits): IExcelWorkbook;
    function LoadSharedFormulaInNextColumn(const MasterFormula: string): string;
    function ManyRows(const RowCount: Integer): string;
    function ManyParagraphs(const ParagraphCount: Integer): string;

  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Default_Limits_AreTheDefaultSizesAndDepth;

    [Test]
    procedure Default_Limits_AreNotUnlimited;

    [Test]
    procedure ReadLimits_OfNewDocuments_AreTheDefault;

    [Test]
    procedure WordLoadFromFile_PartAboveDefaultPartSize_RaisesPartTooLarge;

    [Test]
    procedure ExcelLoadFromFile_PartAboveDefaultPartSize_RaisesPartTooLarge;

    [Test]
    procedure PowerPointLoadFromFile_PartAboveDefaultPartSize_RaisesPartTooLarge;

    [Test]
    procedure WordLoadFromFile_PartAboveDefaultWithRaisedLimits_Loads;

    [Test]
    procedure ExcelLoadFromFile_PartAboveDefaultPackageSize_RaisesPackageTooLarge;

    [Test]
    procedure ExcelLoadFromFile_LargeWorkbookWithDefaultLimits_ReadsEveryRow;

    [Test]
    procedure WordLoadFromFile_LargeDocumentWithDefaultLimits_ReadsEveryParagraph;

    [Test]
    procedure WordLoadFromStream_PartAboveDefaultPartSize_RaisesPartTooLarge;

    [Test]
    procedure ExcelLoadFromStream_PartAboveDefaultPartSize_RaisesPartTooLarge;

    [Test]
    procedure PowerPointLoadFromStream_PartAboveDefaultPartSize_RaisesPartTooLarge;

    [Test]
    procedure GetSheetCountLimit_WithoutOwnCount_IsDefaultCount;

    [Test]
    procedure ExcelLoadFromFile_SheetsAtDefaultSheetCount_ReadsEverySheet;

    [Test]
    procedure ExcelLoadFromFile_SheetsAboveDefaultSheetCount_RaisesTooManySheets;

    [Test]
    procedure ExcelLoadFromFile_SheetsAboveDefaultSheetCountWithUnlimited_RaisesTooManySheets;

    [Test]
    procedure ExcelLoadFromFile_SheetsAboveDefaultWithRaisedSheetCount_ReadsEverySheet;

    [Test]
    procedure ExcelLoadFromFile_SheetsAboveOwnSheetCount_RaisesTooManySheets;

    [Test]
    procedure ExcelLoadFromFile_NegativeFontIndex_ReadsFirstFont;

    [Test]
    [TestCase('FirstColumn', 'A,1')]
    [TestCase('LastColumn', 'XFD,16384')]
    [TestCase('LowerCase', 'xfd,16384')]
    [TestCase('LongestThatFits', 'FXSHRXW,2147483647')]
    [TestCase('OneBeyond', 'FXSHRXX,2147483647')]
    [TestCase('VeryLong', 'ZZZZZZZZZZZZZZZZZZZZZZZZ,2147483647')]
    procedure ColumnLetterToNumber_ColumnName_IsItsNumber(const ColumnName: string; const ExpectedNumber: Integer);

    [Test]
    procedure ExcelLoadFromFile_SharedFormulaWithVeryLongColumnName_KeepsTheName;

    [Test]
    procedure ExcelLoadFromFile_SharedFormulaWithLargestRow_MovesPastIt;
  end;

implementation

uses
  System.IOUtils,
  Office4D.Errors,
  Office4D.Excel.Model,
  Office4D.PowerPoint,
  Office4D.Tests.PackageBuilder,
  Office4D.Word;

const
  PartRootRels     = '_rels/.rels';
  PartWorkbook     = 'xl/workbook.xml';
  PartWorkbookRels = 'xl/_rels/workbook.xml.rels';
  PartStyles       = 'xl/styles.xml';
  PartSheet1       = 'xl/worksheets/sheet1.xml';
  PartDocument     = 'word/document.xml';
  PartSlide1       = 'ppt/slides/slide1.xml';

  SpreadsheetNs  = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  RelationshipNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  RootRelsXml =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + RelationshipNs + '/officeDocument" Target="xl/workbook.xml"/></Relationships>';

  WorkbookFormat = '<workbook xmlns="' + SpreadsheetNs + '" xmlns:r="' + RelationshipNs + '"><sheets>%s</sheets></workbook>';
  SheetFormat    = '<sheet name="Sheet%0:d" sheetId="%0:d" r:id="rId%0:d"/>';

  WorkbookRelsXml =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + RelationshipNs + '/worksheet" Target="worksheets/sheet1.xml"/></Relationships>';

  WorksheetFormat = '<worksheet xmlns="' + SpreadsheetNs + '"><sheetData>%s</sheetData></worksheet>';

  // The first font is bold; the second style names a font below the table.
  NegativeFontIndexStylesXml =
    '<styleSheet xmlns="' + SpreadsheetNs + '">' +
    '<fonts count="2"><font><b/><sz val="11"/><name val="Calibri"/></font><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/>' +
    '<xf numFmtId="0" fontId="-1" fillId="-1" borderId="-1"/></cellXfs>' +
    '</styleSheet>';

  PlainStylesXml  = '<styleSheet xmlns="' + SpreadsheetNs + '"/>';
  StyledCellXml   = '<row r="1"><c r="A1" s="1"><v>1</v></c></row>';
  NumberRowFormat = '<row r="%0:d"><c r="A%0:d"><v>%0:d</v></c><c r="B%0:d"><v>2</v></c><c r="C%0:d"><v>3</v></c>' +
                    '<c r="D%0:d" t="inlineStr"><is><t>row %0:d</t></is></c></row>';
  SharedInNextColumnFormat =
    '<row r="1"><c r="B1"><f t="shared" si="0" ref="B1:C1">%s</f><v>1</v></c><c r="C1"><f t="shared" si="0"/><v>1</v></c></row>';
  SharedInNextRowFormat =
    '<row r="1"><c r="B1"><f t="shared" si="0" ref="B1:B2">%s</f><v>1</v></c></row>' +
    '<row r="2"><c r="B2"><f t="shared" si="0"/><v>1</v></c></row>';

  ParagraphFormat = '<w:p><w:r><w:t>paragraph %d</w:t></w:r></w:p>';
  SmallBodyXml    = '<w:p><w:r><w:t>small</w:t></w:r></w:p>';
  SmallSlideXml   = '<p:sp><p:txBody><a:p><a:r><a:t>small</a:t></a:r></a:p></p:txBody></p:sp>';
  SmallText       = 'small';

  Megabyte: Int64         = 1024 * 1024;
  SizeAboveDefaultPart    = 600 * 1024 * 1024;
  SizeAboveDefaultPackage = $C0000000;
  NoLimit                 = 0;
  RaisedPartSizeMegabytes = 1024;
  LargeRowCount           = 50000;
  LargeParagraphCount     = 20000;

{ TDefaultReadLimitsTests }

procedure TDefaultReadLimitsTests.Setup;
begin
  const UniqueGuid = TGUID.NewGuid;
  const FileName   = Format('default_limits_%s.zip', [UniqueGuid.ToString]);
  FFile := TPath.Combine(TPath.GetTempPath, FileName);
end;

procedure TDefaultReadLimitsTests.TearDown;
begin
  if TFile.Exists(FFile) then
    TFile.Delete(FFile);
end;

procedure TDefaultReadLimitsTests.WriteWorkbookWithSheets(const SheetCount: Integer);
begin
  const Sheets = TStringBuilder.Create;
  try
    for var SheetNumber := 1 to SheetCount do
    begin
      Sheets.AppendFormat(SheetFormat, [SheetNumber]);
    end;

    const WorkbookXml = Format(WorkbookFormat, [Sheets.ToString]);
    TTestPackage.WriteParts(FFile, [TTestPart.Create(PartRootRels, RootRelsXml),
                                    TTestPart.Create(PartWorkbook, WorkbookXml),
                                    TTestPart.Create(PartWorkbookRels, WorkbookRelsXml),
                                    TTestPart.Create(PartSheet1, Format(WorksheetFormat, ['']))]);
  finally
    Sheets.Free;
  end;
end;

function TDefaultReadLimitsTests.LoadWorkbook(const ReadLimits: TPackageReadLimits): IExcelWorkbook;
begin
  Result := TExcelWorkbookFactory.Create;
  Result.ReadLimits := ReadLimits;
  Result.LoadFromFile(FFile);
end;

function TDefaultReadLimitsTests.LoadSharedFormulaInNextColumn(const MasterFormula: string): string;
begin
  TTestPackage.WriteXlsx(FFile, Format(SharedInNextColumnFormat, [MasterFormula]));

  const Workbook  = LoadWorkbook(TPackageReadLimits.Default);
  const Dependent = Workbook.Sheets[0].GetCell('C1');
  Result := Dependent.Formula;
end;

function TDefaultReadLimitsTests.ManyRows(const RowCount: Integer): string;
begin
  const Rows = TStringBuilder.Create;
  try
    for var RowNumber := 1 to RowCount do
    begin
      Rows.AppendFormat(NumberRowFormat, [RowNumber]);
    end;

    Result := Rows.ToString;
  finally
    Rows.Free;
  end;
end;

function TDefaultReadLimitsTests.ManyParagraphs(const ParagraphCount: Integer): string;
begin
  const Paragraphs = TStringBuilder.Create;
  try
    for var ParagraphNumber := 1 to ParagraphCount do
    begin
      Paragraphs.AppendFormat(ParagraphFormat, [ParagraphNumber]);
    end;

    Result := Paragraphs.ToString;
  finally
    Paragraphs.Free;
  end;
end;

procedure TDefaultReadLimitsTests.Default_Limits_AreTheDefaultSizesAndDepth;
begin
  const Limits = TPackageReadLimits.Default;

  Assert.AreEqual(TPackageReadLimits.DefaultMaxPartSize, Limits.MaxPartSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPackageSize, Limits.MaxPackageSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxNestingDepth, Limits.GetNestingDepthLimit);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxSheetCount, Limits.GetSheetCountLimit);
end;

procedure TDefaultReadLimitsTests.Default_Limits_AreNotUnlimited;
begin
  const Limits = TPackageReadLimits.Default;

  Assert.IsFalse(Limits.IsUnlimited);
end;

procedure TDefaultReadLimitsTests.ReadLimits_OfNewDocuments_AreTheDefault;
begin
  const Document     = TWordDocumentFactory.CreateDocument;
  const Workbook     = TExcelWorkbookFactory.Create;
  const Presentation = TPowerPointPresentationFactory.CreatePresentation;

  const DocumentLimits     = Document.ReadLimits;
  const WorkbookLimits     = Workbook.ReadLimits;
  const PresentationLimits = Presentation.ReadLimits;
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPartSize, DocumentLimits.MaxPartSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPackageSize, DocumentLimits.MaxPackageSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPartSize, WorkbookLimits.MaxPartSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPackageSize, WorkbookLimits.MaxPackageSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPartSize, PresentationLimits.MaxPartSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPackageSize, PresentationLimits.MaxPackageSize);
end;

procedure TDefaultReadLimitsTests.WordLoadFromFile_PartAboveDefaultPartSize_RaisesPartTooLarge;
begin
  TTestPackage.WriteDocx(FFile, SmallBodyXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartDocument, SizeAboveDefaultPart);
  const Document = TWordDocumentFactory.CreateDocument;

  Assert.WillRaise(
    procedure
    begin
      Document.LoadFromFile(FFile);
    end,
    EPartTooLarge);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_PartAboveDefaultPartSize_RaisesPartTooLarge;
begin
  TTestPackage.WriteXlsx(FFile, StyledCellXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartSheet1, SizeAboveDefaultPart);
  const Workbook = TExcelWorkbookFactory.Create;

  Assert.WillRaise(
    procedure
    begin
      Workbook.LoadFromFile(FFile);
    end,
    EPartTooLarge);
end;

procedure TDefaultReadLimitsTests.PowerPointLoadFromFile_PartAboveDefaultPartSize_RaisesPartTooLarge;
begin
  TTestPackage.WritePptx(FFile, SmallSlideXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartSlide1, SizeAboveDefaultPart);
  const Presentation = TPowerPointPresentationFactory.CreatePresentation;

  Assert.WillRaise(
    procedure
    begin
      Presentation.LoadFromFile(FFile);
    end,
    EPartTooLarge);
end;

procedure TDefaultReadLimitsTests.WordLoadFromFile_PartAboveDefaultWithRaisedLimits_Loads;
begin
  TTestPackage.WriteDocx(FFile, SmallBodyXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartDocument, SizeAboveDefaultPart);
  const Document = TWordDocumentFactory.CreateDocument;
  const RaisedPartSize = RaisedPartSizeMegabytes * Megabyte;
  Document.ReadLimits := TPackageReadLimits.Create(RaisedPartSize, TPackageReadLimits.DefaultMaxPackageSize);

  Document.LoadFromFile(FFile);

  Assert.AreEqual(SmallText, Document.Paragraphs[0].Text);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_PartAboveDefaultPackageSize_RaisesPackageTooLarge;
begin
  TTestPackage.WriteXlsx(FFile, StyledCellXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartSheet1, SizeAboveDefaultPackage);
  const Workbook = TExcelWorkbookFactory.Create;
  Workbook.ReadLimits := TPackageReadLimits.Create(NoLimit, TPackageReadLimits.DefaultMaxPackageSize);

  Assert.WillRaise(
    procedure
    begin
      Workbook.LoadFromFile(FFile);
    end,
    EPackageTooLarge);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_LargeWorkbookWithDefaultLimits_ReadsEveryRow;
begin
  TTestPackage.WriteXlsx(FFile, ManyRows(LargeRowCount));
  const Workbook = TExcelWorkbookFactory.Create;

  Workbook.LoadFromFile(FFile);

  const LastCell = Workbook.Sheets[0].GetCell(Format('A%d', [LargeRowCount]));
  Assert.AreEqual(Double(LargeRowCount), LastCell.AsFloat);
end;

procedure TDefaultReadLimitsTests.WordLoadFromFile_LargeDocumentWithDefaultLimits_ReadsEveryParagraph;
begin
  TTestPackage.WriteDocx(FFile, ManyParagraphs(LargeParagraphCount));
  const Document = TWordDocumentFactory.CreateDocument;

  Document.LoadFromFile(FFile);

  Assert.AreEqual(LargeParagraphCount, Document.ParagraphCount);
end;

procedure TDefaultReadLimitsTests.WordLoadFromStream_PartAboveDefaultPartSize_RaisesPartTooLarge;
begin
  TTestPackage.WriteDocx(FFile, SmallBodyXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartDocument, SizeAboveDefaultPart);
  const Document = TWordDocumentFactory.CreateDocument;

  const Stream = TFileStream.Create(FFile, fmOpenRead or fmShareDenyWrite);
  try
    Assert.WillRaise(
      procedure
      begin
        Document.LoadFromStream(Stream);
      end,
      EPartTooLarge);
  finally
    Stream.Free;
  end;
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromStream_PartAboveDefaultPartSize_RaisesPartTooLarge;
begin
  TTestPackage.WriteXlsx(FFile, StyledCellXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartSheet1, SizeAboveDefaultPart);
  const Workbook = TExcelWorkbookFactory.Create;

  const Stream = TFileStream.Create(FFile, fmOpenRead or fmShareDenyWrite);
  try
    Assert.WillRaise(
      procedure
      begin
        Workbook.LoadFromStream(Stream);
      end,
      EPartTooLarge);
  finally
    Stream.Free;
  end;
end;

procedure TDefaultReadLimitsTests.PowerPointLoadFromStream_PartAboveDefaultPartSize_RaisesPartTooLarge;
begin
  TTestPackage.WritePptx(FFile, SmallSlideXml);
  TTestPackage.OverwriteDeclaredSize(FFile, PartSlide1, SizeAboveDefaultPart);
  const Presentation = TPowerPointPresentationFactory.CreatePresentation;

  const Stream = TFileStream.Create(FFile, fmOpenRead or fmShareDenyWrite);
  try
    Assert.WillRaise(
      procedure
      begin
        Presentation.LoadFromStream(Stream);
      end,
      EPartTooLarge);
  finally
    Stream.Free;
  end;
end;

procedure TDefaultReadLimitsTests.GetSheetCountLimit_WithoutOwnCount_IsDefaultCount;
begin
  var Limits := TPackageReadLimits.Default;
  Limits.MaxSheetCount := NoLimit;

  const SheetCountLimit = Limits.GetSheetCountLimit;

  Assert.AreEqual(TPackageReadLimits.DefaultMaxSheetCount, SheetCountLimit);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SheetsAtDefaultSheetCount_ReadsEverySheet;
begin
  WriteWorkbookWithSheets(TPackageReadLimits.DefaultMaxSheetCount);

  const Workbook = LoadWorkbook(TPackageReadLimits.Default);

  Assert.AreEqual(TPackageReadLimits.DefaultMaxSheetCount, Workbook.SheetCount);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SheetsAboveDefaultSheetCount_RaisesTooManySheets;
begin
  WriteWorkbookWithSheets(TPackageReadLimits.DefaultMaxSheetCount + 1);

  Assert.WillRaise(
    procedure
    begin
      LoadWorkbook(TPackageReadLimits.Default);
    end,
    ETooManySheets);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SheetsAboveDefaultSheetCountWithUnlimited_RaisesTooManySheets;
begin
  WriteWorkbookWithSheets(TPackageReadLimits.DefaultMaxSheetCount + 1);

  Assert.WillRaise(
    procedure
    begin
      LoadWorkbook(TPackageReadLimits.Unlimited);
    end,
    ETooManySheets);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SheetsAboveDefaultWithRaisedSheetCount_ReadsEverySheet;
begin
  const SheetCount = TPackageReadLimits.DefaultMaxSheetCount + 1;
  WriteWorkbookWithSheets(SheetCount);
  var RaisedLimits := TPackageReadLimits.Default;
  RaisedLimits.MaxSheetCount := SheetCount;

  const Workbook = LoadWorkbook(RaisedLimits);

  Assert.AreEqual(SheetCount, Workbook.SheetCount);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SheetsAboveOwnSheetCount_RaisesTooManySheets;
begin
  const OwnSheetCount = 2;
  WriteWorkbookWithSheets(OwnSheetCount + 1);
  var OwnLimits := TPackageReadLimits.Default;
  OwnLimits.MaxSheetCount := OwnSheetCount;

  Assert.WillRaise(
    procedure
    begin
      LoadWorkbook(OwnLimits);
    end,
    ETooManySheets);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_NegativeFontIndex_ReadsFirstFont;
begin
  TTestPackage.WriteParts(FFile, [TTestPart.Create(PartRootRels, RootRelsXml),
                                  TTestPart.Create(PartWorkbook, Format(WorkbookFormat, [Format(SheetFormat, [1])])),
                                  TTestPart.Create(PartWorkbookRels, WorkbookRelsXml),
                                  TTestPart.Create(PartStyles, NegativeFontIndexStylesXml),
                                  TTestPart.Create(PartSheet1, Format(WorksheetFormat, [StyledCellXml]))]);

  const Workbook = LoadWorkbook(TPackageReadLimits.Default);

  const Cell = Workbook.Sheets[0].GetCell('A1');
  Assert.IsTrue(Cell.Bold);
end;

procedure TDefaultReadLimitsTests.ColumnLetterToNumber_ColumnName_IsItsNumber(const ColumnName: string;
                                                                              const ExpectedNumber: Integer);
begin
  const ColumnNumber = TExcelSheet.ColumnLetterToNumber(ColumnName);

  Assert.AreEqual(ExpectedNumber, ColumnNumber);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SharedFormulaWithVeryLongColumnName_KeepsTheName;
begin
  const MasterFormula = 'ZZZZZZZZZZZZZZZZZZZZZZZZ1+A1';

  const DependentFormula = LoadSharedFormulaInNextColumn(MasterFormula);

  Assert.AreEqual('ZZZZZZZZZZZZZZZZZZZZZZZZ1+B1', DependentFormula);
end;

procedure TDefaultReadLimitsTests.ExcelLoadFromFile_SharedFormulaWithLargestRow_MovesPastIt;
begin
  TTestPackage.WriteXlsx(FFile, Format(SharedInNextRowFormat, ['A2147483647']));

  const Workbook  = LoadWorkbook(TPackageReadLimits.Default);

  const Dependent = Workbook.Sheets[0].GetCell('B2');
  Assert.AreEqual('A2147483648', Dependent.Formula);
end;

end.
