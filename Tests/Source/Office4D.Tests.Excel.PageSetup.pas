unit Office4D.Tests.Excel.PageSetup;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Tests.Samples,
  Office4D.Excel;

type
  [TestFixture]
  TExcelPageSetupTests = class(TOffice4DTests)
  private
    FWorkbook: IExcelWorkbook;
    FTempFile: string;

    function SaveAndReadSheet1Xml: string;
    procedure ReplaceSheet1Xml(const SheetXml: string);
    function ReloadSheet1: IExcelSheet;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure NewSheet_HasNoPageSetup;

    [Test]
    procedure SaveToFile_NoPageSetup_OmitsPageElements;

    [Test]
    procedure SaveToFile_Landscape_WritesOrientation;

    [Test]
    procedure SaveToFile_Portrait_WritesOrientation;

    [Test]
    procedure SaveToFile_Margins_WritesAllSixInInches;

    [Test]
    procedure SaveToFile_FitToPageWidth_WritesSheetPrAndFitAttributes;

    [Test]
    procedure SaveToFile_FullSheet_PageElementsFollowSchemaOrder;

    [Test]
    procedure RoundTrip_PageSetup_IsPreserved;

    [Test]
    procedure RoundTrip_Portrait_IsPreserved;

    [Test]
    procedure LoadFromFile_ExcelFitToWidthWithoutFitToWidthAttribute_IsFitToPageWidth;
  end;

implementation

uses
  System.Zip,
  Office4D.Package;

const
  Sheet1Part = 'xl/worksheets/sheet1.xml';

{ TExcelPageSetupTests }

procedure TExcelPageSetupTests.Setup;
begin
  FWorkbook := TExcelWorkbookFactory.Create;
  FTempFile := TPath.Combine(TPath.GetTempPath, 'pagesetup_test_' + TGUID.NewGuid.ToString + '.xlsx');
end;

procedure TExcelPageSetupTests.TearDown;
begin
  FWorkbook := nil;
  if TFile.Exists(FTempFile) then
    TFile.Delete(FTempFile);
end;

function TExcelPageSetupTests.SaveAndReadSheet1Xml: string;
begin
  FWorkbook.SaveToFile(FTempFile);

  var Package := TOXMLPackage.Create;
  try
    Package.Open(FTempFile);
    Result := Package.GetPartContent(Sheet1Part);
  finally
    Package.Free;
  end;
end;

procedure TExcelPageSetupTests.ReplaceSheet1Xml(const SheetXml: string);
begin
  var Names: TArray<string>;
  var Contents: TArray<TBytes>;
  var Zip := TZipFile.Create;
  try
    Zip.Open(FTempFile, zmRead);
    SetLength(Names, Zip.FileCount);
    SetLength(Contents, Zip.FileCount);
    for var Index := 0 to Zip.FileCount - 1 do
    begin
      Names[Index] := Zip.FileNames[Index];
      Zip.Read(Index, Contents[Index]);
      const PartName = Names[Index].Replace('\', '/');
      const IsSheet1 = SameText(PartName, Sheet1Part);
      if IsSheet1 then
        Contents[Index] := TEncoding.UTF8.GetBytes(SheetXml);
    end;
  finally
    Zip.Free;
  end;

  TFile.Delete(FTempFile);

  Zip := TZipFile.Create;
  try
    Zip.Open(FTempFile, zmWrite);
    for var Index := 0 to High(Names) do
    begin
      Zip.Add(Contents[Index], Names[Index]);
    end;
  finally
    Zip.Free;
  end;
end;

function TExcelPageSetupTests.ReloadSheet1: IExcelSheet;
begin
  FWorkbook.SaveToFile(FTempFile);
  const Loaded = TExcelWorkbookFactory.Create;
  Loaded.LoadFromFile(FTempFile);
  Result := Loaded.Sheets[0];
end;

procedure TExcelPageSetupTests.NewSheet_HasNoPageSetup;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');

  Assert.AreEqual(TExcelPageOrientation.Default, Sheet.PageOrientation);
  Assert.IsFalse(Sheet.HasPageMargins);
  Assert.AreEqual(0.7, Sheet.PageMargins.Left, 0.0001);
  Assert.IsFalse(Sheet.FitToPageWidth);
end;

procedure TExcelPageSetupTests.SaveToFile_NoPageSetup_OmitsPageElements;
begin
  FWorkbook.AddSheet('Sheet1').Cell['A1'].AsString := 'Test';

  const SheetXml = SaveAndReadSheet1Xml;

  Assert.IsFalse(SheetXml.Contains('<sheetPr'), 'sheetPr');
  Assert.IsFalse(SheetXml.Contains('<pageMargins'), 'pageMargins');
  Assert.IsFalse(SheetXml.Contains('<pageSetup'), 'pageSetup');
end;

procedure TExcelPageSetupTests.SaveToFile_Landscape_WritesOrientation;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.PageOrientation := TExcelPageOrientation.Landscape;

  const SheetXml = SaveAndReadSheet1Xml;

  Assert.Contains(SheetXml, '<pageSetup orientation="landscape"/>');
  Assert.IsFalse(SheetXml.Contains('<pageMargins'), 'no margins set');
end;

procedure TExcelPageSetupTests.SaveToFile_Portrait_WritesOrientation;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.PageOrientation := TExcelPageOrientation.Portrait;

  const SheetXml = SaveAndReadSheet1Xml;

  Assert.Contains(SheetXml, '<pageSetup orientation="portrait"/>');
end;

procedure TExcelPageSetupTests.SaveToFile_Margins_WritesAllSixInInches;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.PageMargins := TExcelPageMargins.Create(0.25, 0.25, 0.75, 0.75, 0.3, 0.3);

  const SheetXml = SaveAndReadSheet1Xml;

  Assert.Contains(SheetXml, '<pageMargins left="0.25" right="0.25" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>');
  Assert.IsFalse(SheetXml.Contains('<pageSetup'), 'no orientation set');
end;

procedure TExcelPageSetupTests.SaveToFile_FitToPageWidth_WritesSheetPrAndFitAttributes;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.FitToPageWidth := True;

  const SheetXml = SaveAndReadSheet1Xml;

  const SheetPrPosition = SheetXml.IndexOf('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  const DimensionPosition = SheetXml.IndexOf('<dimension');
  Assert.IsTrue(SheetPrPosition >= 0, 'sheetPr is written');
  Assert.IsTrue(SheetPrPosition < DimensionPosition, 'sheetPr comes before dimension');
  Assert.Contains(SheetXml, '<pageSetup fitToWidth="1" fitToHeight="0"/>');
end;

procedure TExcelPageSetupTests.SaveToFile_FullSheet_PageElementsFollowSchemaOrder;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Header';
  Sheet.Cell['B2'].AsFloat := 1;
  Sheet.SetColumnWidth('A', 20);
  Sheet.MergeCells('A1:B1');
  Sheet.FreezePanes('A2');
  Sheet.Note['B2'] := 'Note';
  Sheet.PageOrientation := TExcelPageOrientation.Landscape;
  Sheet.PageMargins := TExcelPageMargins.Create(0.25, 0.25, 0.75, 0.75, 0.3, 0.3);
  Sheet.FitToPageWidth := True;

  const SheetXml = SaveAndReadSheet1Xml;

  // The order the schema requires, for the elements this sheet produces.
  const Order: TArray<string> = ['<sheetPr', '<dimension', '<sheetViews', '<cols', '<sheetData', '<mergeCells',
    '<pageMargins', '<pageSetup ', '<legacyDrawing'];
  var Previous := -1;
  for var Element in Order do
  begin
    const Position = SheetXml.IndexOf(Element);
    Assert.IsTrue(Position >= 0, Element + ' is written');
    Assert.IsTrue(Position > Previous, Element + ' follows the previous element');
    Previous := Position;
  end;
end;

procedure TExcelPageSetupTests.RoundTrip_PageSetup_IsPreserved;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.PageOrientation := TExcelPageOrientation.Landscape;
  Sheet.PageMargins := TExcelPageMargins.Create(0.25, 0.3, 0.5, 0.6, 0.2, 0.1);
  Sheet.FitToPageWidth := True;

  const Loaded = ReloadSheet1;

  Assert.AreEqual(TExcelPageOrientation.Landscape, Loaded.PageOrientation);
  Assert.IsTrue(Loaded.HasPageMargins);
  Assert.AreEqual(0.25, Loaded.PageMargins.Left, 0.0001);
  Assert.AreEqual(0.3, Loaded.PageMargins.Right, 0.0001);
  Assert.AreEqual(0.5, Loaded.PageMargins.Top, 0.0001);
  Assert.AreEqual(0.6, Loaded.PageMargins.Bottom, 0.0001);
  Assert.AreEqual(0.2, Loaded.PageMargins.Header, 0.0001);
  Assert.AreEqual(0.1, Loaded.PageMargins.Footer, 0.0001);
  Assert.IsTrue(Loaded.FitToPageWidth);
end;

procedure TExcelPageSetupTests.RoundTrip_Portrait_IsPreserved;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.PageOrientation := TExcelPageOrientation.Portrait;

  const Loaded = ReloadSheet1;

  Assert.AreEqual(TExcelPageOrientation.Portrait, Loaded.PageOrientation);
  Assert.IsFalse(Loaded.FitToPageWidth);
end;

procedure TExcelPageSetupTests.LoadFromFile_ExcelFitToWidthWithoutFitToWidthAttribute_IsFitToPageWidth;
begin
  const Sheet = FWorkbook.AddSheet('Sheet1');
  Sheet.Cell['A1'].AsString := 'Test';
  Sheet.PageOrientation := TExcelPageOrientation.Landscape;
  Sheet.FitToPageWidth := True;
  const SheetXml = SaveAndReadSheet1Xml;

  // Excel leaves fitToWidth out when it is 1, its default, and adds a paper size.
  const ExcelSheetXml = SheetXml.Replace('<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>',
                                         '<pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/>');
  Assert.AreNotEqual(SheetXml, ExcelSheetXml, 'pageSetup is replaced');
  ReplaceSheet1Xml(ExcelSheetXml);

  const Loaded = TExcelWorkbookFactory.Create;
  Loaded.LoadFromFile(FTempFile);
  const LoadedSheet = Loaded.Sheets[0];

  Assert.AreEqual(TExcelPageOrientation.Landscape, LoadedSheet.PageOrientation);
  Assert.IsTrue(LoadedSheet.FitToPageWidth);
end;

initialization
  TDUnitX.RegisterTestFixture(TExcelPageSetupTests);

end.
