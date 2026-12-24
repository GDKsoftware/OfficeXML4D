unit Office4D.Tests.Package.ReadLimits;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Errors,
  Office4D.Package,
  Office4D.Package.ReadLimits,
  Office4D.Tests.PackageBuilder;

// The zip64 tests run on compilers whose RTL reads zip64 archives in every
// update: Delphi 12 and later.
{$IF CompilerVersion >= 36.0}
  {$DEFINE ZIP64_READABLE}
{$IFEND}

type
  [TestFixture]
  TPackageReadLimitsTests = class
  private
    FPackage: TOXMLPackage;
    FTempFile: string;

    procedure WriteTwoParts;
    procedure OpenWithLimits(const MaxPartSize, MaxPackageSize: Int64);
    procedure ReadBothParts;
    function LargeText: string;

  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure ReadLimits_OfNewPackage_AreTheDefault;

    [Test]
    procedure GetPartBytes_WithinLimits_ReturnsWholePart;

    [Test]
    procedure GetPartBytes_WithoutLimits_ReadsLargePart;

    [Test]
    procedure GetPartBytes_DeclaredSizeAboveMaxPartSize_RaisesPartTooLarge;

    [Test]
    procedure GetPartBytes_UnderstatedSizeAboveMaxPartSize_RaisesPartTooLarge;

    [Test]
    procedure GetPartBytes_DeclaredTotalAboveMaxPackageSize_RaisesPackageTooLarge;

    [Test]
    procedure GetPartBytes_UnderstatedTotalAboveMaxPackageSize_RaisesPackageTooLarge;

    {$IFDEF ZIP64_READABLE}
    [Test]
    procedure GetPartBytes_Zip64PartWithDefaultLimits_ReturnsWholePart;

    [Test]
    procedure GetPartBytes_Zip64PartAboveMaxPartSize_RaisesPartTooLarge;
    {$ENDIF}

    [Test]
    procedure Open_AfterReadingParts_StartsNewTotal;

    [Test]
    procedure WordLoadFromFile_PartAboveMaxPartSize_RaisesPartTooLarge;

    [Test]
    procedure ExcelLoadFromFile_PartAboveMaxPartSize_RaisesPartTooLarge;

    [Test]
    procedure PowerPointLoadFromFile_PartAboveMaxPartSize_RaisesPartTooLarge;
  end;

implementation

uses
  Office4D.Word,
  Office4D.Excel,
  Office4D.PowerPoint;

const
  FirstPartName       = 'first.xml';
  SecondPartName      = 'second.xml';
  PartLength          = 600;
  LargePartLength     = 100000;
  UnderstatedSize     = 10;
  MaxPartBelowPart    = 500;
  MaxPartAbovePart    = 1000;
  MaxPackageBelowBoth = 1000;
  MaxPackageAboveBoth = 2000;
  NoLimit             = 0;
  FillCharacter       = 'A';

  WordBodyFormat       = '<w:p><w:r><w:t>%s</w:t></w:r></w:p>';
  ExcelSheetDataFormat = '<row r="1"><c r="A1" t="inlineStr"><is><t>%s</t></is></c></row>';
  SlideShapeFormat     = '<p:sp><p:txBody><a:p><a:r><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>';

procedure TPackageReadLimitsTests.Setup;
begin
  FPackage := TOXMLPackage.Create;
  const UniqueGuid   = TGUID.NewGuid;
  const UniqueId     = UniqueGuid.ToString;
  const TempFileName = Format('limits_test_%s.zip', [UniqueId]);
  const TempFolder   = TPath.GetTempPath;
  FTempFile := TPath.Combine(TempFolder, TempFileName);
end;

procedure TPackageReadLimitsTests.TearDown;
begin
  FPackage.Free;
  const HasTempFile = TFile.Exists(FTempFile);
  if HasTempFile then
    TFile.Delete(FTempFile);
end;

procedure TPackageReadLimitsTests.ReadLimits_OfNewPackage_AreTheDefault;
begin
  const Limits = FPackage.ReadLimits;
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPartSize, Limits.MaxPartSize);
  Assert.AreEqual(TPackageReadLimits.DefaultMaxPackageSize, Limits.MaxPackageSize);
end;

procedure TPackageReadLimitsTests.GetPartBytes_WithinLimits_ReturnsWholePart;
begin
  WriteTwoParts;
  OpenWithLimits(MaxPartAbovePart, MaxPackageAboveBoth);

  const PartBytes = FPackage.GetPartBytes(FirstPartName);

  const ExpectedText = StringOfChar(FillCharacter, PartLength);
  const PartText     = TEncoding.UTF8.GetString(PartBytes);
  Assert.AreEqual(ExpectedText, PartText);
end;

procedure TPackageReadLimitsTests.GetPartBytes_WithoutLimits_ReadsLargePart;
begin
  const LargePart = TTestPart.Create(FirstPartName, LargeText);
  TTestPackage.WriteParts(FTempFile, [LargePart]);
  FPackage.ReadLimits := TPackageReadLimits.Unlimited;
  FPackage.Open(FTempFile);

  const PartBytes = FPackage.GetPartBytes(FirstPartName);

  const ReadLength: Integer = Length(PartBytes);
  Assert.AreEqual(LargePartLength, ReadLength);
end;

procedure TPackageReadLimitsTests.GetPartBytes_DeclaredSizeAboveMaxPartSize_RaisesPartTooLarge;
begin
  WriteTwoParts;
  OpenWithLimits(MaxPartBelowPart, NoLimit);

  Assert.WillRaise(
    procedure
    begin
      FPackage.GetPartBytes(FirstPartName);
    end,
    EPartTooLarge);
end;

procedure TPackageReadLimitsTests.GetPartBytes_UnderstatedSizeAboveMaxPartSize_RaisesPartTooLarge;
begin
  WriteTwoParts;
  TTestPackage.OverwriteDeclaredSize(FTempFile, FirstPartName, UnderstatedSize);
  OpenWithLimits(MaxPartBelowPart, NoLimit);

  Assert.WillRaise(
    procedure
    begin
      FPackage.GetPartBytes(FirstPartName);
    end,
    EPartTooLarge);
end;

procedure TPackageReadLimitsTests.GetPartBytes_DeclaredTotalAboveMaxPackageSize_RaisesPackageTooLarge;
begin
  WriteTwoParts;
  OpenWithLimits(NoLimit, MaxPackageBelowBoth);

  Assert.WillRaise(ReadBothParts, EPackageTooLarge);
end;

procedure TPackageReadLimitsTests.GetPartBytes_UnderstatedTotalAboveMaxPackageSize_RaisesPackageTooLarge;
begin
  WriteTwoParts;
  TTestPackage.OverwriteDeclaredSize(FTempFile, FirstPartName, UnderstatedSize);
  TTestPackage.OverwriteDeclaredSize(FTempFile, SecondPartName, UnderstatedSize);
  OpenWithLimits(NoLimit, MaxPackageBelowBoth);

  Assert.WillRaise(ReadBothParts, EPackageTooLarge);
end;

{$IFDEF ZIP64_READABLE}
procedure TPackageReadLimitsTests.GetPartBytes_Zip64PartWithDefaultLimits_ReturnsWholePart;
begin
  const PartText = StringOfChar(FillCharacter, PartLength);
  TTestPackage.WriteZip64Part(FTempFile, TTestPart.Create(FirstPartName, PartText));
  FPackage.Open(FTempFile);

  const PartBytes = FPackage.GetPartBytes(FirstPartName);

  Assert.AreEqual(PartText, TEncoding.UTF8.GetString(PartBytes));
end;

procedure TPackageReadLimitsTests.GetPartBytes_Zip64PartAboveMaxPartSize_RaisesPartTooLarge;
begin
  const PartText = StringOfChar(FillCharacter, PartLength);
  TTestPackage.WriteZip64Part(FTempFile, TTestPart.Create(FirstPartName, PartText));
  OpenWithLimits(MaxPartBelowPart, NoLimit);

  Assert.WillRaise(
    procedure
    begin
      FPackage.GetPartBytes(FirstPartName);
    end,
    EPartTooLarge);
end;
{$ENDIF}

procedure TPackageReadLimitsTests.Open_AfterReadingParts_StartsNewTotal;
begin
  WriteTwoParts;
  OpenWithLimits(NoLimit, MaxPackageBelowBoth);
  FPackage.GetPartBytes(FirstPartName);

  FPackage.Open(FTempFile);

  Assert.WillNotRaise(
    procedure
    begin
      FPackage.GetPartBytes(SecondPartName);
    end);
end;

procedure TPackageReadLimitsTests.WordLoadFromFile_PartAboveMaxPartSize_RaisesPartTooLarge;
begin
  const Body = Format(WordBodyFormat, [LargeText]);
  TTestPackage.WriteDocx(FTempFile, Body);
  const Document = TWordDocumentFactory.CreateDocument;
  const Limits   = TPackageReadLimits.Create(MaxPartAbovePart, NoLimit);
  Document.ReadLimits := Limits;

  Assert.WillRaise(
    procedure
    begin
      Document.LoadFromFile(FTempFile);
    end,
    EPartTooLarge);
end;

procedure TPackageReadLimitsTests.ExcelLoadFromFile_PartAboveMaxPartSize_RaisesPartTooLarge;
begin
  const SheetData = Format(ExcelSheetDataFormat, [LargeText]);
  TTestPackage.WriteXlsx(FTempFile, SheetData);
  const Workbook = TExcelWorkbookFactory.Create;
  const Limits   = TPackageReadLimits.Create(MaxPartAbovePart, NoLimit);
  Workbook.ReadLimits := Limits;

  Assert.WillRaise(
    procedure
    begin
      Workbook.LoadFromFile(FTempFile);
    end,
    EPartTooLarge);
end;

procedure TPackageReadLimitsTests.PowerPointLoadFromFile_PartAboveMaxPartSize_RaisesPartTooLarge;
begin
  const Slide = Format(SlideShapeFormat, [LargeText]);
  TTestPackage.WritePptx(FTempFile, Slide);
  const Presentation = TPowerPointPresentationFactory.CreatePresentation;
  const Limits       = TPackageReadLimits.Create(MaxPartAbovePart, NoLimit);
  Presentation.ReadLimits := Limits;

  Assert.WillRaise(
    procedure
    begin
      Presentation.LoadFromFile(FTempFile);
    end,
    EPartTooLarge);
end;

procedure TPackageReadLimitsTests.WriteTwoParts;
begin
  const PartText = StringOfChar(FillCharacter, PartLength);
  TTestPackage.WriteParts(FTempFile, [TTestPart.Create(FirstPartName, PartText),
                                      TTestPart.Create(SecondPartName, PartText)]);
end;

procedure TPackageReadLimitsTests.OpenWithLimits(const MaxPartSize, MaxPackageSize: Int64);
begin
  const Limits = TPackageReadLimits.Create(MaxPartSize, MaxPackageSize);
  FPackage.ReadLimits := Limits;
  FPackage.Open(FTempFile);
end;

procedure TPackageReadLimitsTests.ReadBothParts;
begin
  FPackage.GetPartBytes(FirstPartName);
  FPackage.GetPartBytes(SecondPartName);
end;

function TPackageReadLimitsTests.LargeText: string;
begin
  Result := StringOfChar(FillCharacter, LargePartLength);
end;

end.
