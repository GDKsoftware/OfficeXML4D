unit Office4D.Tests.InputLimits;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Excel,
  Office4D.Word,
  Office4D.Tests.PackageBuilder;

type
  /// <summary>
  /// What a workbook reader and writer do with input at and beyond the bounds
  /// of the format: column ranges, long format codes, shared formulas and
  /// values that end up in attributes.
  /// </summary>
  [TestFixture]
  TExcelInputLimitsTests = class
  private
    FSourceFile: string;
    FSavedFile: string;

    function LoadSheet(const WorksheetContentXml: string): IExcelWorkbook;
    function LoadSheetWithLimits(const WorksheetContentXml: string; const MaxPackageSize: Int64): IExcelWorkbook;
    function LoadStyledCell(const FormatCode: string): IExcelCell;
    procedure WriteWorkbook(const WorksheetContentXml, StylesXml: string);
    function SharedFormulaRows(const MasterFormula: string; const DependentCount: Integer): string;
    function SavedPart(const PartName: string): string;

  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure LoadFromFile_ColumnRangeBeyondLastColumn_StopsAtLastColumn;

    [Test]
    procedure LoadFromFile_ColumnRangeBeforeFirstColumn_StartsAtFirstColumn;

    [Test]
    procedure LoadFromFile_ColumnRangeUpToLastColumn_IsOneRange;

    [Test]
    procedure SaveToFile_LoadedColumnRange_WritesOneColElement;

    [Test]
    procedure SetColumnWidth_InsideColumnRange_SplitsTheRange;

    [Test]
    procedure SetColumnRangeWidth_AcrossRanges_ReplacesWhatItCovers;

    [Test]
    procedure SetColumnRangeWidth_BeyondTheSheet_KeepsTheColumnsOfTheSheet;

    [Test]
    procedure SetColumnWidth_EmptyColumnName_SetsNoWidth;

    [Test]
    procedure SaveToFile_ColumnWidthWithManyDecimals_WritesEachDecimal;

    [Test]
    procedure DeleteColumn_InsideColumnRange_ShortensTheRange;

    [Test]
    [TestCase('IsoDate', 'yyyy-mm-dd|True', '|')]
    [TestCase('TimeWithMeridiem', 'h:mm AM/PM|True', '|')]
    [TestCase('DateBetweenLiterals', '0 "a" d "b"|True', '|')]
    [TestCase('Number', '0.00|False', '|')]
    [TestCase('LiteralWithDateLetters', '"days" 0|False', '|')]
    [TestCase('ColourTag', '[Red]0.0|False', '|')]
    [TestCase('DateInSecondSection', '0;yyyy|False', '|')]
    [TestCase('UnterminatedLiteral', '0"yyyy|False', '|')]
    [TestCase('General', 'General|False', '|')]
    [TestCase('EmptyFirstSection', ';;;|False', '|')]
    [TestCase('OnlyLiteral', '"yyyy"|False', '|')]
    procedure LoadFromFile_NumberFormat_ClassifiesDates(const FormatCode: string; const ExpectedDate: Boolean);

    [Test]
    procedure LoadFromFile_LongNumberFormat_ClassifiesDates;

    [Test]
    procedure LoadFromFile_SharedFormulaWithManyReferences_MovesEachReference;

    [Test]
    procedure LoadFromFile_SharedFormulaWithoutRelativeReference_KeepsTheFormula;

    [Test]
    procedure LoadFromFile_SharedFormulaLeftOfAndAboveItsMaster_KeepsReferenceThatWouldLeaveTheSheet;

    [Test]
    procedure LoadFromFile_SharedFormulasAboveMaxPackageSize_RaisesPackageTooLarge;

    [Test]
    procedure LoadFromFile_SharedFormulasWithinMaxPackageSize_ReadsEveryFormula;

    [Test]
    procedure LoadFromFile_SharedFormulasWithoutLimits_ReadsEveryFormula;

    [Test]
    procedure MergeCells_SameRangeTwice_KeepsOne;

    [Test]
    procedure MergeCells_SameRangeAfterDeleteRow_KeepsOne;

    [Test]
    procedure SaveToFile_MergedRangeWithMarkup_WritesEscapedReference;

    [Test]
    procedure SaveToFile_CellAddressWithMarkup_RaisesWorkbookException;

    [Test]
    procedure SaveToFile_NoteAddressWithMarkup_RaisesWorkbookException;

    [Test]
    procedure SaveToFile_FontNameAndFormatWithSeparator_SurviveRoundTrip;

    [Test]
    procedure SaveToFile_ManyStyles_KeepsStyleOfEachCell;
  end;

  /// <summary>
  /// What a document reader and writer do with deep nesting, long field
  /// paragraphs and values that end up in attributes or part names.
  /// </summary>
  [TestFixture]
  TWordInputLimitsTests = class
  private
    FFile: string;

    function NestedParagraphs(const Depth: Integer): string;
    function NestedAlternateContent(const Depth: Integer): string;
    function LoadBody(const BodyXml: string; const MaxNestingDepth: Integer): IWordDocument;
    function SavedPart(const Document: IWordDocument; const PartName: string): string;

  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure LoadFromFile_ParagraphsAtDefaultDepth_ReadsInnermostParagraph;

    [Test]
    procedure LoadFromFile_ParagraphsBeyondDefaultDepth_RaisesNestingTooDeep;

    [Test]
    procedure LoadFromFile_ParagraphsAtOwnDepth_ReadsInnermostParagraph;

    [Test]
    procedure LoadFromFile_ParagraphsBeyondOwnDepth_RaisesNestingTooDeep;

    [Test]
    procedure LoadFromFile_AlternateContentAtDefaultDepth_ReadsInnermostChoice;

    [Test]
    procedure LoadFromFile_AlternateContentBeyondDefaultDepth_RaisesNestingTooDeep;

    [Test]
    procedure TryExtract_ParagraphWithRepeatedFields_RestoresFormat;

    [Test]
    procedure TryExtract_UnfinishedParagraphBeforePageNumber_FindsPageNumber;

    [Test]
    procedure SaveToFile_ImageExtensionWithMarkup_WritesPlainExtension;

    [Test]
    procedure SaveToFile_ImageWithoutExtension_WritesFallbackExtension;

    [Test]
    procedure SaveToFile_CellShadingWithMarkup_WritesEscapedFill;

    [Test]
    procedure SaveToFile_BorderColorWithMarkup_WritesEscapedColor;

    [Test]
    procedure SaveToFile_RepeatedHyperlinks_ShareOneRelationship;
  end;

  [TestFixture]
  TXmlInputLimitsTests = class
  public
    [Test]
    procedure Escape_ControlCharacters_LeavesThemOut;

    [Test]
    procedure Escape_TabAndLineBreaks_KeepsThem;

    [Test]
    procedure Escape_UnpairedSurrogate_LeavesItOut;

    [Test]
    procedure Escape_SurrogatePair_KeepsIt;

    [Test]
    procedure Escape_MarkupCharacters_WritesEntities;

    [Test]
    procedure Escape_PlainText_ReturnsIt;

    [Test]
    procedure ReduceAlternateContent_WithinMaxNestingDepth_KeepsInnermostChoice;

    [Test]
    procedure ReduceAlternateContent_BeyondMaxNestingDepth_RaisesNestingTooDeep;

    [Test]
    procedure ReduceAlternateContent_ManySiblings_ReducesEach;
  end;

  [TestFixture]
  TMetadataInputLimitsTests = class
  public
    [Test]
    procedure Parse_UnfinishedElements_ReturnsNoTitle;

    [Test]
    procedure Parse_ValueWithEntity_DecodesIt;

    [Test]
    procedure Parse_OwnPrefixForNamespace_ReadsProperty;

    [Test]
    procedure Parse_UndeclaredNamespace_ReadsConventionalPrefix;

    [Test]
    procedure Parse_PropertyWithChildElement_ReturnsNoValue;

    [Test]
    procedure Parse_ElementWithPropertyNameInOtherNamespace_IsNotTheProperty;
  end;

  [TestFixture]
  TPackageInputLimitsTests = class
  private
    FFile: string;

  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure PartExists_OtherCaseAndSeparator_FindsPart;

    [Test]
    procedure GetPartContent_NameUsedTwice_ReadsFirstEntry;

    [Test]
    procedure PartExists_ManyParts_FindsEach;

    [Test]
    procedure Create_WithoutNestingDepth_UsesDefaultDepth;

    [Test]
    procedure GetNestingDepthLimit_OfUnlimited_IsDefaultDepth;

    [Test]
    procedure GetNestingDepthLimit_OwnDepth_IsThatDepth;
  end;

implementation

uses
  Office4D.Errors,
  Office4D.Excel.Model,
  Office4D.Metadata,
  Office4D.Package,
  Office4D.Package.ReadLimits,
  Office4D.Word.PageNumber,
  Office4D.Xml;

const
  PartRootRels     = '_rels/.rels';
  PartWorkbook     = 'xl/workbook.xml';
  PartWorkbookRels = 'xl/_rels/workbook.xml.rels';
  PartStyles       = 'xl/styles.xml';
  PartSheet1       = 'xl/worksheets/sheet1.xml';
  PartDocument     = 'word/document.xml';
  PartContentTypes = '[Content_Types].xml';

  SpreadsheetNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  RootRelsXml =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" ' +
    'Target="xl/workbook.xml"/></Relationships>';

  WorkbookXml =
    '<workbook xmlns="' + SpreadsheetNs + '" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';

  WorkbookRelsXml =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ' +
    'Target="worksheets/sheet1.xml"/></Relationships>';

  WorksheetFormat = '<worksheet xmlns="' + SpreadsheetNs + '">%s</worksheet>';

  // Style 1 is the only one with a number format: the custom format 200.
  StylesFormat =
    '<styleSheet xmlns="' + SpreadsheetNs + '">' +
    '<numFmts count="1"><numFmt numFmtId="200" formatCode="%s"/></numFmts>' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="200" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>' +
    '</styleSheet>';

  PlainStylesXml       = '<styleSheet xmlns="' + SpreadsheetNs + '"/>';
  EmptySheetDataXml    = '<sheetData/>';
  ColumnRangeFormat    = '<cols><col min="%d" max="%d" width="%s" customWidth="1"/></cols>' + EmptySheetDataXml;
  StyledCellXml        = '<sheetData><row r="1"><c r="A1" s="1"><v>45000</v></c></row></sheetData>';
  SharedMasterFormat   = '<row r="1"><c r="B1"><f t="shared" si="0" ref="B1:B%d">%s</f><v>1</v></c></row>';
  SharedDependentFormat = '<row r="%0:d"><c r="B%0:d"><f t="shared" si="0"/><v>1</v></c></row>';

  // The master cell B2 comes after the cell A1 that shares its formula.
  SharedBeforeMasterXml =
    '<sheetData><row r="1"><c r="A1"><f t="shared" si="0"/><v>1</v></c></row>' +
    '<row r="2"><c r="B2"><f t="shared" si="0" ref="A1:B2">A1+C3</f><v>1</v></c></row></sheetData>';
  AddressWithMarkup    = 'A1"/><x y="';

  LastColumnName       = 'XFD';
  LastColumnNumber     = 16384;
  LargestInteger       = 2147483647;
  NoLimit              = 0;
  LongFormulaLength    = 2000;
  DependentCount       = 50;
  PackageSizeBelowFormulas = 50000;
  PackageSizeAboveFormulas = 1000000;

  LongFormatLength         = 250;
  FieldCount               = 20;
  UnfinishedElementCount   = 3;
  InnermostText            = 'innermost';
  ParagraphWithTextFormat  = '<w:p><w:r><w:t>%s</w:t></w:r></w:p>';
  ChoiceStartXml           = '<mc:AlternateContent><mc:Choice Requires="wps">';
  ChoiceEndXml             = '</mc:Choice><mc:Fallback><w:p><w:r><w:t>fallback</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>';
  RightAlignedStartXml     = '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>';

  CorePropertiesNs = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
  DublinCoreNs     = 'http://purl.org/dc/elements/1.1/';

{ TExcelInputLimitsTests }

procedure TExcelInputLimitsTests.Setup;
begin
  const UniqueId = TGUID.NewGuid.ToString;
  FSourceFile := TPath.Combine(TPath.GetTempPath, Format('limits_source_%s.xlsx', [UniqueId]));
  FSavedFile  := TPath.Combine(TPath.GetTempPath, Format('limits_saved_%s.xlsx', [UniqueId]));
end;

procedure TExcelInputLimitsTests.TearDown;
begin
  if TFile.Exists(FSourceFile) then
    TFile.Delete(FSourceFile);
  if TFile.Exists(FSavedFile) then
    TFile.Delete(FSavedFile);
end;

procedure TExcelInputLimitsTests.WriteWorkbook(const WorksheetContentXml, StylesXml: string);
begin
  TTestPackage.WriteParts(FSourceFile, [TTestPart.Create(PartRootRels, RootRelsXml),
                                        TTestPart.Create(PartWorkbook, WorkbookXml),
                                        TTestPart.Create(PartWorkbookRels, WorkbookRelsXml),
                                        TTestPart.Create(PartStyles, StylesXml),
                                        TTestPart.Create(PartSheet1, Format(WorksheetFormat, [WorksheetContentXml]))]);
end;

function TExcelInputLimitsTests.LoadSheet(const WorksheetContentXml: string): IExcelWorkbook;
begin
  Result := LoadSheetWithLimits(WorksheetContentXml, NoLimit);
end;

function TExcelInputLimitsTests.LoadSheetWithLimits(const WorksheetContentXml: string;
                                                    const MaxPackageSize: Int64): IExcelWorkbook;
begin
  WriteWorkbook(WorksheetContentXml, PlainStylesXml);

  Result := TExcelWorkbookFactory.Create;
  Result.ReadLimits := TPackageReadLimits.Create(NoLimit, MaxPackageSize);
  Result.LoadFromFile(FSourceFile);
end;

function TExcelInputLimitsTests.LoadStyledCell(const FormatCode: string): IExcelCell;
begin
  const EscapedFormatCode = TXml.Escape(FormatCode);
  WriteWorkbook(StyledCellXml, Format(StylesFormat, [EscapedFormatCode]));

  const Workbook = TExcelWorkbookFactory.Create;
  Workbook.LoadFromFile(FSourceFile);
  Result := Workbook.Sheets[0].GetCell('A1');
end;

function TExcelInputLimitsTests.SharedFormulaRows(const MasterFormula: string; const DependentCount: Integer): string;
begin
  const Rows = TStringBuilder.Create;
  try
    Rows.Append('<sheetData>');
    Rows.AppendFormat(SharedMasterFormat, [DependentCount + 1, MasterFormula]);
    for var Row := 2 to DependentCount + 1 do
    begin
      Rows.AppendFormat(SharedDependentFormat, [Row]);
    end;
    Rows.Append('</sheetData>');

    Result := Rows.ToString;
  finally
    Rows.Free;
  end;
end;

function TExcelInputLimitsTests.SavedPart(const PartName: string): string;
begin
  const Package = TOXMLPackage.Create;
  try
    Package.Open(FSavedFile);
    Result := Package.GetPartContent(PartName);
  finally
    Package.Free;
  end;
end;

procedure TExcelInputLimitsTests.LoadFromFile_ColumnRangeBeyondLastColumn_StopsAtLastColumn;
begin
  const Workbook = LoadSheet(Format(ColumnRangeFormat, [1, LargestInteger, '9']));

  const Sheet  = Workbook.Sheets[0] as TExcelSheet;
  const Ranges = Sheet.ColumnWidths.ToArray;
  Assert.AreEqual<Integer>(1, Length(Ranges));
  Assert.AreEqual(LastColumnNumber, Ranges[0].LastColumn);
  Assert.AreEqual(Double(9), Sheet.GetColumnWidth(LastColumnName), 0.001);
end;

procedure TExcelInputLimitsTests.LoadFromFile_ColumnRangeBeforeFirstColumn_StartsAtFirstColumn;
begin
  const Workbook = LoadSheet(Format(ColumnRangeFormat, [-5, 2, '9']));

  const Sheet  = Workbook.Sheets[0] as TExcelSheet;
  const Ranges = Sheet.ColumnWidths.ToArray;
  Assert.AreEqual<Integer>(1, Length(Ranges));
  Assert.AreEqual(1, Ranges[0].FirstColumn);
  Assert.AreEqual(2, Ranges[0].LastColumn);
end;

procedure TExcelInputLimitsTests.LoadFromFile_ColumnRangeUpToLastColumn_IsOneRange;
begin
  const Workbook = LoadSheet(Format(ColumnRangeFormat, [LastColumnNumber - 1, LastColumnNumber, '12.5']));

  const Sheet = Workbook.Sheets[0];
  Assert.AreEqual(Double(12.5), Sheet.GetColumnWidth('XFC'), 0.001);
  Assert.AreEqual(Double(12.5), Sheet.GetColumnWidth(LastColumnName), 0.001);
  Assert.AreEqual(Double(0), Sheet.GetColumnWidth('XFB'), 0.001);
end;

procedure TExcelInputLimitsTests.SaveToFile_LoadedColumnRange_WritesOneColElement;
begin
  const Workbook = LoadSheet(Format(ColumnRangeFormat, [2, 5, '12']));

  Workbook.SaveToFile(FSavedFile);

  const SheetXml = SavedPart(PartSheet1);
  Assert.Contains(SheetXml, '<cols><col min="2" max="5" width="12" customWidth="1"/></cols>');
end;

procedure TExcelInputLimitsTests.SetColumnWidth_InsideColumnRange_SplitsTheRange;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1') as TExcelSheet;
  Sheet.SetColumnRangeWidth(1, 10, 9);

  Sheet.SetColumnWidth('C', 20);

  Assert.AreEqual(3, Sheet.ColumnWidths.Count);
  Assert.AreEqual(Double(9), Sheet.GetColumnWidth('B'), 0.001);
  Assert.AreEqual(Double(20), Sheet.GetColumnWidth('C'), 0.001);
  Assert.AreEqual(Double(9), Sheet.GetColumnWidth('D'), 0.001);
  Assert.AreEqual(Double(9), Sheet.GetColumnWidth('J'), 0.001);
  Assert.AreEqual(Double(0), Sheet.GetColumnWidth('K'), 0.001);
end;

procedure TExcelInputLimitsTests.SetColumnRangeWidth_AcrossRanges_ReplacesWhatItCovers;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1') as TExcelSheet;
  Sheet.SetColumnRangeWidth(1, 3, 5);
  Sheet.SetColumnRangeWidth(5, 5, 6);
  Sheet.SetColumnRangeWidth(7, 9, 7);

  Sheet.SetColumnRangeWidth(3, 8, 30);

  const Ranges = Sheet.ColumnWidths.ToArray;
  Assert.AreEqual<Integer>(3, Length(Ranges));
  Assert.AreEqual(Double(5), Sheet.GetColumnWidth('B'), 0.001);
  Assert.AreEqual(Double(30), Sheet.GetColumnWidth('C'), 0.001);
  Assert.AreEqual(Double(30), Sheet.GetColumnWidth('E'), 0.001);
  Assert.AreEqual(Double(30), Sheet.GetColumnWidth('H'), 0.001);
  Assert.AreEqual(Double(7), Sheet.GetColumnWidth('I'), 0.001);
end;

procedure TExcelInputLimitsTests.SetColumnRangeWidth_BeyondTheSheet_KeepsTheColumnsOfTheSheet;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1') as TExcelSheet;

  Sheet.SetColumnRangeWidth(-5, LargestInteger, 9);

  const Ranges = Sheet.ColumnWidths.ToArray;
  Assert.AreEqual<Integer>(1, Length(Ranges));
  Assert.AreEqual(1, Ranges[0].FirstColumn);
  Assert.AreEqual(LastColumnNumber, Ranges[0].LastColumn);
end;

procedure TExcelInputLimitsTests.SetColumnWidth_EmptyColumnName_SetsNoWidth;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1') as TExcelSheet;

  Sheet.SetColumnWidth('', 9);

  Assert.AreEqual(0, Sheet.ColumnWidths.Count);
end;

procedure TExcelInputLimitsTests.SaveToFile_ColumnWidthWithManyDecimals_WritesEachDecimal;
begin
  const Workbook = LoadSheet(Format(ColumnRangeFormat, [2, 2, '8.7109375']));

  Workbook.SaveToFile(FSavedFile);

  const SheetXml = SavedPart(PartSheet1);
  Assert.Contains(SheetXml, '<col min="2" max="2" width="8.7109375" customWidth="1"/>');
end;

procedure TExcelInputLimitsTests.DeleteColumn_InsideColumnRange_ShortensTheRange;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1') as TExcelSheet;
  Sheet.SetColumnRangeWidth(2, 4, 9);
  Sheet.SetColumnWidth('F', 20);

  Sheet.DeleteColumn('C');

  Assert.AreEqual(Double(9), Sheet.GetColumnWidth('B'), 0.001);
  Assert.AreEqual(Double(9), Sheet.GetColumnWidth('C'), 0.001);
  Assert.AreEqual(Double(0), Sheet.GetColumnWidth('D'), 0.001);
  Assert.AreEqual(Double(20), Sheet.GetColumnWidth('E'), 0.001);
end;

procedure TExcelInputLimitsTests.LoadFromFile_NumberFormat_ClassifiesDates(const FormatCode: string;
                                                                           const ExpectedDate: Boolean);
begin
  const Cell = LoadStyledCell(FormatCode) as TExcelCell;

  const IsDate = (Cell.CellType = TCellType.DateTime);
  Assert.AreEqual(ExpectedDate, IsDate);
end;

procedure TExcelInputLimitsTests.LoadFromFile_LongNumberFormat_ClassifiesDates;
begin
  const LongLiteralRun = StringOfChar('-', LongFormatLength);
  const DateCell       = LoadStyledCell('yyyy' + LongLiteralRun) as TExcelCell;
  const NumberCell     = LoadStyledCell('0' + LongLiteralRun) as TExcelCell;

  Assert.IsTrue(DateCell.CellType = TCellType.DateTime);
  Assert.IsTrue(NumberCell.CellType = TCellType.Number);
end;

procedure TExcelInputLimitsTests.LoadFromFile_SharedFormulaWithManyReferences_MovesEachReference;
begin
  const ReferenceCount = 500;
  var MasterFormula    := 'A1';
  var ExpectedFormula  := 'A3';
  for var Reference := 2 to ReferenceCount do
  begin
    MasterFormula   := MasterFormula + '+$A$1+A1';
    ExpectedFormula := ExpectedFormula + '+$A$1+A3';
  end;

  const Workbook = LoadSheet(SharedFormulaRows(MasterFormula, 2));

  const Sheet = Workbook.Sheets[0];
  Assert.AreEqual(MasterFormula, Sheet.GetCell('B1').Formula);
  Assert.AreEqual(ExpectedFormula, Sheet.GetCell('B3').Formula);
end;

procedure TExcelInputLimitsTests.LoadFromFile_SharedFormulaWithoutRelativeReference_KeepsTheFormula;
begin
  const MasterFormula = 'SUM($A$1:$A$9)*2';

  const Workbook = LoadSheet(SharedFormulaRows(MasterFormula, 2));

  Assert.AreEqual(MasterFormula, Workbook.Sheets[0].GetCell('B3').Formula);
end;

procedure TExcelInputLimitsTests.LoadFromFile_SharedFormulaLeftOfAndAboveItsMaster_KeepsReferenceThatWouldLeaveTheSheet;
begin
  const Workbook = LoadSheet(SharedBeforeMasterXml);

  const Dependent = Workbook.Sheets[0].GetCell('A1');
  Assert.AreEqual('A1+B2', Dependent.Formula);
end;

procedure TExcelInputLimitsTests.LoadFromFile_SharedFormulasAboveMaxPackageSize_RaisesPackageTooLarge;
begin
  const MasterFormula = 'A1+' + StringOfChar('1', LongFormulaLength);
  const SheetDataXml  = SharedFormulaRows(MasterFormula, DependentCount);

  Assert.WillRaise(
    procedure
    begin
      LoadSheetWithLimits(SheetDataXml, PackageSizeBelowFormulas);
    end,
    EPackageTooLarge);
end;

procedure TExcelInputLimitsTests.LoadFromFile_SharedFormulasWithinMaxPackageSize_ReadsEveryFormula;
begin
  const MasterFormula = 'A1+' + StringOfChar('1', LongFormulaLength);
  const LastRow       = DependentCount + 1;

  const Workbook = LoadSheetWithLimits(SharedFormulaRows(MasterFormula, DependentCount), PackageSizeAboveFormulas);

  const LastFormula = Workbook.Sheets[0].GetCell(Format('B%d', [LastRow])).Formula;
  Assert.StartsWith(Format('A%d+', [LastRow]), LastFormula);
  Assert.AreEqual<Integer>(Length(MasterFormula) + 1, Length(LastFormula));
end;

procedure TExcelInputLimitsTests.LoadFromFile_SharedFormulasWithoutLimits_ReadsEveryFormula;
begin
  const MasterFormula = 'A1+' + StringOfChar('1', LongFormulaLength);
  const LastRow       = DependentCount + 1;

  const Workbook = LoadSheet(SharedFormulaRows(MasterFormula, DependentCount));

  const LastFormula = Workbook.Sheets[0].GetCell(Format('B%d', [LastRow])).Formula;
  Assert.StartsWith(Format('A%d+', [LastRow]), LastFormula);
end;

procedure TExcelInputLimitsTests.MergeCells_SameRangeTwice_KeepsOne;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1');

  Sheet.MergeCells('A1:B2');
  Sheet.MergeCells('a1:b2');
  Sheet.MergeCells('C1:D2');

  const MergedRanges = Sheet.GetMergedRanges;
  Assert.AreEqual<Integer>(2, Length(MergedRanges));
  Assert.AreEqual('A1:B2', MergedRanges[0]);
  Assert.AreEqual('C1:D2', MergedRanges[1]);
end;

procedure TExcelInputLimitsTests.MergeCells_SameRangeAfterDeleteRow_KeepsOne;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1') as TExcelSheet;
  Sheet.MergeCells('A1:B2');
  Sheet.MergeCells('A5:B6');
  Sheet.DeleteRow(4);

  Sheet.MergeCells('A1:B2');
  Sheet.MergeCells('A4:B5');

  Assert.AreEqual<Integer>(2, Length(Sheet.GetMergedRanges));
end;

procedure TExcelInputLimitsTests.SaveToFile_MergedRangeWithMarkup_WritesEscapedReference;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1');
  Sheet.GetCell('A1').AsString := 'merged';
  Sheet.MergeCells('A1:B2"/><x y="');

  Workbook.SaveToFile(FSavedFile);

  const SheetXml = SavedPart(PartSheet1);
  Assert.Contains(SheetXml, '<mergeCell ref="A1:B2&quot;/&gt;&lt;X Y=&quot;"/>');
end;

procedure TExcelInputLimitsTests.SaveToFile_CellAddressWithMarkup_RaisesWorkbookException;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1');
  Sheet.GetCell(AddressWithMarkup).AsString := 'value';

  Assert.WillRaise(
    procedure
    begin
      Workbook.SaveToFile(FSavedFile);
    end,
    EExcelWorkbookException);
end;

procedure TExcelInputLimitsTests.SaveToFile_NoteAddressWithMarkup_RaisesWorkbookException;
begin
  const Workbook = TExcelWorkbookFactory.Create;
  const Sheet    = Workbook.AddSheet('Sheet1');
  Sheet.GetCell('A1').AsString := 'value';
  Sheet.Note[AddressWithMarkup] := 'note';

  Assert.WillRaise(
    procedure
    begin
      Workbook.SaveToFile(FSavedFile);
    end,
    EExcelWorkbookException);
end;

procedure TExcelInputLimitsTests.SaveToFile_FontNameAndFormatWithSeparator_SurviveRoundTrip;
begin
  const FontName     = 'Arial|9"/><x y="';
  const NumberFormat = '0.0"|%7C|%"';
  const Workbook     = TExcelWorkbookFactory.Create;
  const Cell         = Workbook.AddSheet('Sheet1').GetCell('A1');
  Cell.AsFloat      := 1.5;
  Cell.FontName     := FontName;
  Cell.FontSize     := 14;
  Cell.Bold         := True;
  Cell.NumberFormat := NumberFormat;

  Workbook.SaveToFile(FSavedFile);

  const Reloaded = TExcelWorkbookFactory.Create;
  Reloaded.LoadFromFile(FSavedFile);
  const ReloadedCell = Reloaded.Sheets[0].GetCell('A1');
  Assert.AreEqual(FontName, ReloadedCell.FontName);
  Assert.AreEqual(Double(14), ReloadedCell.FontSize, 0.001);
  Assert.IsTrue(ReloadedCell.Bold);
  Assert.AreEqual(NumberFormat, ReloadedCell.NumberFormat);
end;

procedure TExcelInputLimitsTests.SaveToFile_ManyStyles_KeepsStyleOfEachCell;
begin
  const StyleCount = 300;
  const Workbook   = TExcelWorkbookFactory.Create;
  const Sheet      = Workbook.AddSheet('Sheet1');
  for var Row := 1 to StyleCount do
  begin
    const Cell = Sheet.GetCell(Format('A%d', [Row]));
    Cell.AsFloat         := Row;
    Cell.BackgroundColor := Cardinal(Row);
    Cell.FontName        := Format('Font %d', [Row]);
    Cell.NumberFormat    := Format('0.0"x%d"', [Row]);
    Cell.BorderColor[[TExcelBorderSide.Top]] := Cardinal(Row);
    Cell.BorderStyle[[TExcelBorderSide.Top]] := TExcelBorderStyle.Thin;
    Sheet.SetRowHeight(StyleCount + Row, 20);
  end;

  Workbook.SaveToFile(FSavedFile);

  const Reloaded = TExcelWorkbookFactory.Create;
  Reloaded.LoadFromFile(FSavedFile);
  const ReloadedSheet = Reloaded.Sheets[0];
  for var Row := 1 to StyleCount do
  begin
    const Cell = ReloadedSheet.GetCell(Format('A%d', [Row]));
    Assert.AreEqual(Cardinal(Row), Cell.BackgroundColor);
    Assert.AreEqual(Format('Font %d', [Row]), Cell.FontName);
    Assert.AreEqual(Format('0.0"x%d"', [Row]), Cell.NumberFormat);
    Assert.AreEqual(Cardinal(Row), Cell.BorderColor[[TExcelBorderSide.Top]]);
    Assert.AreEqual(Double(20), ReloadedSheet.GetRowHeight(StyleCount + Row), 0.001);
  end;
end;

{ TWordInputLimitsTests }

procedure TWordInputLimitsTests.Setup;
begin
  const UniqueId = TGUID.NewGuid.ToString;
  FFile := TPath.Combine(TPath.GetTempPath, Format('limits_%s.docx', [UniqueId]));
end;

procedure TWordInputLimitsTests.TearDown;
begin
  if TFile.Exists(FFile) then
    TFile.Delete(FFile);
end;

// Depth paragraphs inside each other; only the innermost one holds text.
function TWordInputLimitsTests.NestedParagraphs(const Depth: Integer): string;
begin
  const Xml = TStringBuilder.Create;
  try
    for var Level := 2 to Depth do
    begin
      Xml.Append('<w:p>');
    end;
    Xml.AppendFormat(ParagraphWithTextFormat, [InnermostText]);
    for var Level := 2 to Depth do
    begin
      Xml.Append('</w:p>');
    end;

    Result := Xml.ToString;
  finally
    Xml.Free;
  end;
end;

// Depth mc:AlternateContent elements inside each other's first choice.
function TWordInputLimitsTests.NestedAlternateContent(const Depth: Integer): string;
begin
  const Xml = TStringBuilder.Create;
  try
    for var Level := 1 to Depth do
    begin
      Xml.Append(ChoiceStartXml);
    end;
    Xml.AppendFormat(ParagraphWithTextFormat, [InnermostText]);
    for var Level := 1 to Depth do
    begin
      Xml.Append(ChoiceEndXml);
    end;

    Result := Xml.ToString;
  finally
    Xml.Free;
  end;
end;

function TWordInputLimitsTests.LoadBody(const BodyXml: string; const MaxNestingDepth: Integer): IWordDocument;
begin
  TTestPackage.WriteDocx(FFile, BodyXml);

  Result := TWordDocumentFactory.CreateDocument;
  Result.ReadLimits := TPackageReadLimits.Create(NoLimit, NoLimit, MaxNestingDepth);
  Result.LoadFromFile(FFile);
end;

function TWordInputLimitsTests.SavedPart(const Document: IWordDocument; const PartName: string): string;
begin
  Document.SaveToFile(FFile);

  const Package = TOXMLPackage.Create;
  try
    Package.Open(FFile);
    Result := Package.GetPartContent(PartName);
  finally
    Package.Free;
  end;
end;

procedure TWordInputLimitsTests.LoadFromFile_ParagraphsAtDefaultDepth_ReadsInnermostParagraph;
begin
  const BodyXml = NestedParagraphs(TPackageReadLimits.DefaultMaxNestingDepth);

  const Document = LoadBody(BodyXml, NoLimit);

  Assert.AreEqual(1, Document.ParagraphCount);
  Assert.AreEqual(InnermostText, Document.Paragraphs[0].Runs[0].Text);
end;

procedure TWordInputLimitsTests.LoadFromFile_ParagraphsBeyondDefaultDepth_RaisesNestingTooDeep;
begin
  const BodyXml = NestedParagraphs(TPackageReadLimits.DefaultMaxNestingDepth + 1);

  Assert.WillRaise(
    procedure
    begin
      LoadBody(BodyXml, NoLimit);
    end,
    ENestingTooDeep);
end;

procedure TWordInputLimitsTests.LoadFromFile_ParagraphsAtOwnDepth_ReadsInnermostParagraph;
begin
  const OwnDepth = 3;

  const Document = LoadBody(NestedParagraphs(OwnDepth), OwnDepth);

  Assert.AreEqual(1, Document.ParagraphCount);
end;

procedure TWordInputLimitsTests.LoadFromFile_ParagraphsBeyondOwnDepth_RaisesNestingTooDeep;
begin
  const OwnDepth = 3;
  const BodyXml  = NestedParagraphs(OwnDepth + 1);

  Assert.WillRaiseDescendant(
    procedure
    begin
      LoadBody(BodyXml, OwnDepth);
    end,
    EPackageLimitExceeded,
    'A nesting limit is a read limit');
end;

procedure TWordInputLimitsTests.LoadFromFile_AlternateContentAtDefaultDepth_ReadsInnermostChoice;
begin
  const BodyXml = NestedAlternateContent(TPackageReadLimits.DefaultMaxNestingDepth);

  const Document = LoadBody(BodyXml, NoLimit);

  Assert.AreEqual(1, Document.ParagraphCount);
  Assert.AreEqual(InnermostText, Document.Paragraphs[0].Runs[0].Text);
end;

procedure TWordInputLimitsTests.LoadFromFile_AlternateContentBeyondDefaultDepth_RaisesNestingTooDeep;
begin
  const BodyXml = NestedAlternateContent(TPackageReadLimits.DefaultMaxNestingDepth + 1);

  Assert.WillRaise(
    procedure
    begin
      LoadBody(BodyXml, NoLimit);
    end,
    ENestingTooDeep);
end;

procedure TWordInputLimitsTests.TryExtract_ParagraphWithRepeatedFields_RestoresFormat;
begin
  const Wording = TStringBuilder.Create;
  try
    for var Field := 1 to FieldCount do
    begin
      Wording.Append(PageNumberToken);
      Wording.Append(' / ');
      Wording.Append(PageCountToken);
    end;
    const PageNumberFormat = Wording.ToString;
    const Content          = TWordPageNumberParagraph.BuildXml(PageNumberFormat);

    var RestoredFormat: string;
    var RemainingContent: string;
    const IsFound = TWordPageNumberParagraph.TryExtract(Content, RestoredFormat, RemainingContent);

    Assert.IsTrue(IsFound);
    Assert.AreEqual(PageNumberFormat, RestoredFormat);
    Assert.AreEqual('', RemainingContent);
  finally
    Wording.Free;
  end;
end;

procedure TWordInputLimitsTests.TryExtract_UnfinishedParagraphBeforePageNumber_FindsPageNumber;
begin
  const UnfinishedXml = RightAlignedStartXml + '<w:r><w:t>Draft</w:t></w:r></w:p>';
  const ParagraphXml  = TWordPageNumberParagraph.BuildXml(DefaultPageNumberFormat);

  var RestoredFormat: string;
  var RemainingContent: string;
  const IsFound = TWordPageNumberParagraph.TryExtract(UnfinishedXml + ParagraphXml, RestoredFormat, RemainingContent);

  Assert.IsTrue(IsFound);
  Assert.AreEqual(DefaultPageNumberFormat, RestoredFormat);
  Assert.AreEqual(UnfinishedXml, RemainingContent);
end;

procedure TWordInputLimitsTests.SaveToFile_ImageExtensionWithMarkup_WritesPlainExtension;
begin
  const Document   = TWordDocumentFactory.CreateDocument;
  const ImageBytes = TEncoding.UTF8.GetBytes('image');
  Document.AddParagraph.AddRun('').AddImage(ImageBytes, 'P"n<g', 10, 20);

  const ContentTypesXml = SavedPart(Document, PartContentTypes);

  Assert.Contains(ContentTypesXml, '<Default Extension="png" ContentType="image/png"/>');
  const Package = TOXMLPackage.Create;
  try
    Package.Open(FFile);
    Assert.IsTrue(Package.PartExists('word/media/image1.png'));
    Assert.Contains(Package.GetPartContent('word/_rels/document.xml.rels'), 'Target="media/image1.png"');
  finally
    Package.Free;
  end;
end;

procedure TWordInputLimitsTests.SaveToFile_ImageWithoutExtension_WritesFallbackExtension;
begin
  const Document   = TWordDocumentFactory.CreateDocument;
  const ImageBytes = TEncoding.UTF8.GetBytes('image');
  Document.AddParagraph.AddRun('').AddImage(ImageBytes, '"/>', 10, 20);

  const ContentTypesXml = SavedPart(Document, PartContentTypes);

  Assert.Contains(ContentTypesXml, '<Default Extension="bin" ');
end;

procedure TWordInputLimitsTests.SaveToFile_CellShadingWithMarkup_WritesEscapedFill;
begin
  const Document = TWordDocumentFactory.CreateDocument;
  const Table    = Document.AddTable(1, 1);
  Table.Cells[0, 0].Shading := 'FFFFFF"/><w:x w:y="';

  const DocumentXml = SavedPart(Document, PartDocument);

  Assert.Contains(DocumentXml, 'w:fill="FFFFFF&quot;/&gt;&lt;w:x w:y=&quot;"/>');
end;

procedure TWordInputLimitsTests.SaveToFile_BorderColorWithMarkup_WritesEscapedColor;
begin
  const Document = TWordDocumentFactory.CreateDocument;
  const Table    = Document.AddTable(1, 1);
  Table.Borders := TTableBorders.Box(TTableBorder.Create(TBorderStyle.Single, 4, '000000"<'));

  const DocumentXml = SavedPart(Document, PartDocument);

  Assert.Contains(DocumentXml, 'w:color="000000&quot;&lt;"');
  Assert.DoesNotContain(DocumentXml, '000000"<');
end;

procedure TWordInputLimitsTests.SaveToFile_RepeatedHyperlinks_ShareOneRelationship;
begin
  const Document  = TWordDocumentFactory.CreateDocument;
  const Paragraph = Document.AddParagraph;
  Paragraph.AddRun('first').Hyperlink  := 'https://example.com/a';
  Paragraph.AddRun('second').Hyperlink := 'https://example.com/b';
  Paragraph.AddRun('third').Hyperlink  := 'https://example.com/a';

  const DocumentXml = SavedPart(Document, PartDocument);

  const FirstLink  = '<w:hyperlink r:id="rId1">';
  const SecondLink = '<w:hyperlink r:id="rId2">';
  const FirstUse   = Pos(FirstLink, DocumentXml);
  const SecondUse  = Pos(SecondLink, DocumentXml);
  const ThirdUse   = Pos(FirstLink, DocumentXml, SecondUse);
  Assert.IsTrue((FirstUse > 0) and (SecondUse > FirstUse) and (ThirdUse > SecondUse));
end;

{ TXmlInputLimitsTests }

procedure TXmlInputLimitsTests.Escape_ControlCharacters_LeavesThemOut;
begin
  const Escaped = TXml.Escape('a'#0'b'#1'c'#11'd'#31'e'#$FFFE'f'#$FFFF'g');

  Assert.AreEqual('abcdefg', Escaped);
end;

procedure TXmlInputLimitsTests.Escape_TabAndLineBreaks_KeepsThem;
begin
  const Text = 'a'#9'b'#10'c'#13'd';

  Assert.AreEqual(Text, TXml.Escape(Text));
end;

procedure TXmlInputLimitsTests.Escape_UnpairedSurrogate_LeavesItOut;
begin
  const Escaped = TXml.Escape('a'#$D83D'b'#$DE00'c'#$D83D);

  Assert.AreEqual('abc', Escaped);
end;

procedure TXmlInputLimitsTests.Escape_SurrogatePair_KeepsIt;
begin
  const Text = 'a'#$D83D#$DE00'<';

  Assert.AreEqual('a'#$D83D#$DE00'&lt;', TXml.Escape(Text));
end;

procedure TXmlInputLimitsTests.Escape_MarkupCharacters_WritesEntities;
begin
  const Escaped = TXml.Escape('<a href="x" b=''y''>&</a>');

  Assert.AreEqual('&lt;a href=&quot;x&quot; b=&apos;y&apos;&gt;&amp;&lt;/a&gt;', Escaped);
end;

procedure TXmlInputLimitsTests.Escape_PlainText_ReturnsIt;
begin
  const Text = 'Plain text, with punctuation: 100%.';

  Assert.AreEqual(Text, TXml.Escape(Text));
end;

procedure TXmlInputLimitsTests.ReduceAlternateContent_WithinMaxNestingDepth_KeepsInnermostChoice;
begin
  const Xml = '<a/>' + ChoiceStartXml + '<b/>' + ChoiceStartXml + '<c/>' + ChoiceEndXml + '<d/>' + ChoiceEndXml + '<e/>';

  const Reduced = TXml.ReduceAlternateContent(Xml, 2);

  Assert.AreEqual('<a/><b/><c/><d/><e/>', Reduced);
end;

procedure TXmlInputLimitsTests.ReduceAlternateContent_BeyondMaxNestingDepth_RaisesNestingTooDeep;
begin
  const Xml = ChoiceStartXml + ChoiceStartXml + ChoiceStartXml + '<c/>' + ChoiceEndXml + ChoiceEndXml + ChoiceEndXml;

  Assert.WillRaise(
    procedure
    begin
      TXml.ReduceAlternateContent(Xml, 2);
    end,
    ENestingTooDeep);
end;

procedure TXmlInputLimitsTests.ReduceAlternateContent_ManySiblings_ReducesEach;
begin
  const SiblingCount = 2000;
  const Xml          = TStringBuilder.Create;
  const Expected     = TStringBuilder.Create;
  try
    for var Sibling := 1 to SiblingCount do
    begin
      Xml.Append(ChoiceStartXml).Append('<c/>').Append(ChoiceEndXml);
      Expected.Append('<c/>');
    end;

    const Reduced = TXml.ReduceAlternateContent(Xml.ToString, 1);

    Assert.AreEqual(Expected.ToString, Reduced);
  finally
    Expected.Free;
    Xml.Free;
  end;
end;

{ TMetadataInputLimitsTests }

procedure TMetadataInputLimitsTests.Parse_UnfinishedElements_ReturnsNoTitle;
begin
  const Unfinished = TStringBuilder.Create;
  const Parser     = TMetadataParser.Create;
  try
    for var Element := 1 to UnfinishedElementCount do
    begin
      Unfinished.Append('<dc:title ');
    end;

    const Metadata = Parser.Parse(Unfinished.ToString);

    Assert.AreEqual('', Metadata.Title);
    Assert.AreEqual('', Metadata.LastModifiedBy);
  finally
    Parser.Free;
    Unfinished.Free;
  end;
end;

procedure TMetadataInputLimitsTests.Parse_ValueWithEntity_DecodesIt;
begin
  const CoreXml = Format('<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s"><dc:title>A &amp; B</dc:title>' +
                         '</cp:coreProperties>', [CorePropertiesNs, DublinCoreNs]);
  const Parser  = TMetadataParser.Create;
  try
    const Metadata = Parser.Parse(CoreXml);

    Assert.AreEqual('A & B', Metadata.Title);
  finally
    Parser.Free;
  end;
end;

procedure TMetadataInputLimitsTests.Parse_OwnPrefixForNamespace_ReadsProperty;
begin
  const CoreXml = Format('<core:coreProperties xmlns:core="%s" xmlns:d="%s"><d:title> Report </d:title>' +
                         '<core:category>Finance</core:category></core:coreProperties>', [CorePropertiesNs, DublinCoreNs]);
  const Parser  = TMetadataParser.Create;
  try
    const Metadata = Parser.Parse(CoreXml);

    Assert.AreEqual('Report', Metadata.Title);
    Assert.AreEqual('Finance', Metadata.Category);
  finally
    Parser.Free;
  end;
end;

procedure TMetadataInputLimitsTests.Parse_UndeclaredNamespace_ReadsConventionalPrefix;
begin
  const Parser = TMetadataParser.Create;
  try
    const Metadata = Parser.Parse('<cp:coreProperties><dc:title>Report</dc:title><cp:revision>7</cp:revision></cp:coreProperties>');

    Assert.AreEqual('Report', Metadata.Title);
    Assert.AreEqual('7', Metadata.Revision);
  finally
    Parser.Free;
  end;
end;

procedure TMetadataInputLimitsTests.Parse_PropertyWithChildElement_ReturnsNoValue;
begin
  const Parser = TMetadataParser.Create;
  try
    const Metadata = Parser.Parse('<cp:coreProperties><dc:title>Report <b>2026</b></dc:title></cp:coreProperties>');

    Assert.AreEqual('', Metadata.Title);
  finally
    Parser.Free;
  end;
end;

procedure TMetadataInputLimitsTests.Parse_ElementWithPropertyNameInOtherNamespace_IsNotTheProperty;
begin
  const Parser = TMetadataParser.Create;
  try
    const Metadata = Parser.Parse('<cp:coreProperties><x:subtitle>Other</x:subtitle><dc:title>Report</dc:title></cp:coreProperties>');

    Assert.AreEqual('Report', Metadata.Title);
  finally
    Parser.Free;
  end;
end;

{ TPackageInputLimitsTests }

procedure TPackageInputLimitsTests.Setup;
begin
  const UniqueId = TGUID.NewGuid.ToString;
  FFile := TPath.Combine(TPath.GetTempPath, Format('limits_%s.zip', [UniqueId]));
end;

procedure TPackageInputLimitsTests.TearDown;
begin
  if TFile.Exists(FFile) then
    TFile.Delete(FFile);
end;

procedure TPackageInputLimitsTests.PartExists_OtherCaseAndSeparator_FindsPart;
begin
  TTestPackage.WriteParts(FFile, [TTestPart.Create('Word/Document.xml', '<a/>')]);
  const Package = TOXMLPackage.Create;
  try
    Package.Open(FFile);

    Assert.IsTrue(Package.PartExists('word\document.XML'));
    Assert.AreEqual('<a/>', Package.GetPartContent('WORD/document.xml'));
    Assert.IsFalse(Package.PartExists('word/document'));
  finally
    Package.Free;
  end;
end;

procedure TPackageInputLimitsTests.GetPartContent_NameUsedTwice_ReadsFirstEntry;
begin
  TTestPackage.WriteParts(FFile, [TTestPart.Create('part.xml', '<first/>'),
                                  TTestPart.Create('PART.xml', '<second/>')]);
  const Package = TOXMLPackage.Create;
  try
    Package.Open(FFile);

    Assert.AreEqual('<first/>', Package.GetPartContent('part.xml'));
    Assert.AreEqual('<first/>', Package.GetPartContent('PART.xml'));
  finally
    Package.Free;
  end;
end;

procedure TPackageInputLimitsTests.PartExists_ManyParts_FindsEach;
begin
  const PartCount = 3000;
  var Parts: TArray<TTestPart>;
  SetLength(Parts, PartCount);
  for var Index := 0 to PartCount - 1 do
  begin
    Parts[Index] := TTestPart.Create(Format('parts/part%d.xml', [Index]), Format('<p n="%d"/>', [Index]));
  end;
  TTestPackage.WriteParts(FFile, Parts);

  const Package = TOXMLPackage.Create;
  try
    Package.Open(FFile);
    Package.ReadLimits := TPackageReadLimits.Create(1000, 1000000);

    for var Index := 0 to PartCount - 1 do
    begin
      const PartName = Format('parts/part%d.xml', [Index]);
      Assert.AreEqual(Format('<p n="%d"/>', [Index]), Package.GetPartContent(PartName));
    end;
    Assert.IsFalse(Package.PartExists(Format('parts/part%d.xml', [PartCount])));
  finally
    Package.Free;
  end;
end;

procedure TPackageInputLimitsTests.Create_WithoutNestingDepth_UsesDefaultDepth;
begin
  const Limits = TPackageReadLimits.Create(1000, 2000);

  Assert.AreEqual(TPackageReadLimits.DefaultMaxNestingDepth, Limits.MaxNestingDepth);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxNestingDepth, Limits.GetNestingDepthLimit);
end;

procedure TPackageInputLimitsTests.GetNestingDepthLimit_OfUnlimited_IsDefaultDepth;
begin
  var Limits: TPackageReadLimits;
  Limits.MaxPartSize     := NoLimit;
  Limits.MaxPackageSize  := NoLimit;
  Limits.MaxNestingDepth := NoLimit;

  Assert.IsTrue(Limits.IsUnlimited);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxNestingDepth, Limits.GetNestingDepthLimit);
end;

procedure TPackageInputLimitsTests.GetNestingDepthLimit_OwnDepth_IsThatDepth;
begin
  const Limits = TPackageReadLimits.Create(NoLimit, NoLimit, 5);

  Assert.IsTrue(Limits.IsUnlimited);
  Assert.AreEqual(5, Limits.GetNestingDepthLimit);
end;

end.
