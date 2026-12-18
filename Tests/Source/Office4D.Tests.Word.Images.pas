unit Office4D.Tests.Word.Images;

interface

uses
  System.SysUtils,
  System.Classes,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Word,
  Office4D.Tests.PackageBuilder;

type
  [TestFixture]
  TWordImageTests = class
  private
    FDoc: IWordDocument;
    FTempFile: string;

    procedure LoadBodyWithParts(const BodyXml: string; const Parts: TArray<TTestPart>);
    function DocumentRelsPart(const RelationshipsXml: string): TTestPart;
    function ImageRelationship(const Id, Target: string): string;
    function DrawingParagraph(const RelationshipId: string; const Width, Height: Integer): string;
    function DrawingRun(const RelationshipId: string; const Width, Height: Integer): string;
    function VmlParagraph(const Style, RelationshipId: string): string;
    function TableCell(const CellXml: string): string;
    function ImageText(const Image: TWordImage): string;
    procedure LoadThreeImageDocument;
    procedure WriteDocumentWithTextBeforeLargeImage;
    procedure LoadWithLimits(const MaxPartSize, MaxPackageSize: Int64);
    function CountMediaParts(const Stream: TStream): Integer;

  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Drawing_WithEmbeddedBlip_ReadsBytesExtensionAndPartName;

    [Test]
    procedure Drawing_WithExtent_ReadsSizeInEmu;

    [Test]
    procedure Drawing_WithTargetFromPackageRoot_ResolvesPart;

    [Test]
    [TestCase('Points', 'width:72pt;height:36pt,914400,457200')]
    [TestCase('Inches', 'width:1in;height:0.5in,914400,457200')]
    [TestCase('Centimeters', 'width:2.54cm;height:1.27cm,914400,457200')]
    [TestCase('Millimeters', 'width:25.4mm;height:12.7mm,914400,457200')]
    [TestCase('Pixels', 'width:96px;height:48px,914400,457200')]
    [TestCase('NoSize', 'position:absolute,0,0')]
    procedure VmlImageData_WithShapeStyle_ReadsImageAndSize(const Style: string; const ExpectedWidth, ExpectedHeight: Integer);

    [Test]
    procedure Images_InParagraphsAndTableCells_FollowDocumentOrder;

    [Test]
    procedure Run_WithTextAroundDrawing_KeepsRunOrder;

    [Test]
    [TestCase('ExternalTarget', 'rId1,image,http://example.com/remote.png,External')]
    [TestCase('MissingPart', 'rId1,image,media/missing.png,Internal')]
    [TestCase('UnknownId', 'rId9,image,media/image1.png,Internal')]
    [TestCase('NotAnImage', 'rId1,header,media/image1.png,Internal')]
    procedure Drawing_WithUnusableRelationship_IsSkipped(const BlipRelationshipId, RelationshipType, Target, TargetMode: string);

    [Test]
    procedure RoundTrip_LoadSaveLoad_KeepsImages;

    [Test]
    procedure RoundTrip_LoadSave_WritesEachImageOnce;

    [Test]
    procedure Images_IndexOutOfRange_RaisesArgumentOutOfRange;

    [Test]
    procedure AddImage_OnNewDocument_IsListedWithoutPartName;

    [Test]
    procedure LoadFromFile_ImageAboveMaxPartSize_RaisesPartTooLarge;

    [Test]
    procedure LoadFromFile_ImageAboveMaxPackageSize_RaisesPackageTooLarge;
  end;

implementation

uses
  System.Zip,
  Office4D.Errors,
  Office4D.Package.ReadLimits;

const
  RelationshipsNs       = 'http://schemas.openxmlformats.org/package/2006/relationships';
  RelationshipTypeBase  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  ImageRelationshipType = 'image';
  FirstRelationshipId   = 'rId1';
  SecondRelationshipId  = 'rId2';
  ThirdRelationshipId   = 'rId3';
  FirstImageTarget      = 'media/image1.png';
  SecondImageTarget     = 'media/image2.gif';
  ThirdImageTarget      = 'media/image3.emf';
  PngExtension          = 'png';
  InternalTargetMode    = 'Internal';

  DocumentRelsPartName = 'word/_rels/document.xml.rels';
  FirstImagePartName   = 'word/media/image1.png';
  SecondImagePartName  = 'word/media/image2.gif';
  ThirdImagePartName   = 'word/media/image3.emf';
  FirstImageText       = 'first image bytes';
  SecondImageText      = 'second image bytes';
  ThirdImageText       = 'third image bytes';
  MediaFolder          = 'word/media/';

  RelationshipsXmlFormat   = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                             '<Relationships xmlns="%s">%s</Relationships>';
  RelationshipXmlFormat    = '<Relationship Id="%s" Type="%s%s" Target="%s" TargetMode="%s"/>';
  SingleRunParagraphFormat = '<w:p><w:r>%s</w:r></w:p>';
  DrawingRunFormat         = '<w:drawing><wp:inline><wp:extent cx="%d" cy="%d"/>' +
                             '<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="%s"/>' +
                             '</pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
  VmlParagraphFormat       = '<w:p><w:r><w:pict><v:shape style="%s"><v:imagedata r:id="%s" o:title=""/>' +
                             '</v:shape></w:pict></w:r></w:p>';
  TextAroundDrawingFormat  = '<w:p><w:r><w:t>Before</w:t>%s<w:t>After</w:t></w:r></w:p>';
  TableCellFormat          = '<w:tbl><w:tr><w:tc>%s</w:tc></w:tr></w:tbl>';
  TextParagraphXml         = '<w:p><w:r><w:t>Text</w:t></w:r></w:p>';
  ExpectedText             = 'Text';

  FirstWidth  = 1905000;
  FirstHeight = 952500;
  ThirdWidth  = 457200;
  ThirdHeight = 228600;
  VmlStyle    = 'width:72pt;height:36pt';

  LargeImageLength = 100000;
  ImageSizeLimit   = 10000;
  NoLimit          = 0;
  FillCharacter    = 'A';

procedure TWordImageTests.Setup;
begin
  FDoc := TWordDocumentFactory.CreateDocument;
  const UniqueGuid   = TGUID.NewGuid;
  const UniqueId     = UniqueGuid.ToString;
  const TempFileName = Format('images_test_%s.docx', [UniqueId]);
  const TempFolder   = TPath.GetTempPath;
  FTempFile := TPath.Combine(TempFolder, TempFileName);
end;

procedure TWordImageTests.TearDown;
begin
  FDoc := nil;
  const HasTempFile = TFile.Exists(FTempFile);
  if HasTempFile then
    TFile.Delete(FTempFile);
end;

procedure TWordImageTests.Drawing_WithEmbeddedBlip_ReadsBytesExtensionAndPartName;
begin
  const Relationships = ImageRelationship(FirstRelationshipId, FirstImageTarget);
  const Body          = DrawingParagraph(FirstRelationshipId, FirstWidth, FirstHeight);

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(FirstImagePartName, FirstImageText)]);

  const Image          = FDoc.Images[0];
  const ImageContent   = ImageText(Image);
  const FirstParagraph = FDoc.Paragraphs[0];
  const FirstRun       = FirstParagraph.Runs[0];
  Assert.AreEqual(1, FDoc.ImageCount);
  Assert.AreEqual(FirstImageText, ImageContent);
  Assert.AreEqual(PngExtension, Image.Extension);
  Assert.AreEqual(FirstImagePartName, Image.PartName);
  Assert.IsTrue(FirstRun.HasImage);
end;

procedure TWordImageTests.Drawing_WithExtent_ReadsSizeInEmu;
begin
  const Relationships = ImageRelationship(FirstRelationshipId, FirstImageTarget);
  const Body          = DrawingParagraph(FirstRelationshipId, FirstWidth, FirstHeight);

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(FirstImagePartName, FirstImageText)]);

  const Image = FDoc.Images[0];
  Assert.AreEqual(FirstWidth, Image.Width);
  Assert.AreEqual(FirstHeight, Image.Height);
end;

procedure TWordImageTests.Drawing_WithTargetFromPackageRoot_ResolvesPart;
begin
  const Relationships = ImageRelationship(FirstRelationshipId, '/word/media/image1.png');
  const Body          = DrawingParagraph(FirstRelationshipId, FirstWidth, FirstHeight);

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(FirstImagePartName, FirstImageText)]);

  const Image = FDoc.Images[0];
  Assert.AreEqual(FirstImagePartName, Image.PartName);
end;

procedure TWordImageTests.VmlImageData_WithShapeStyle_ReadsImageAndSize(const Style: string;
                                                                         const ExpectedWidth, ExpectedHeight: Integer);
begin
  const Relationships = ImageRelationship(FirstRelationshipId, SecondImageTarget);
  const Body          = VmlParagraph(Style, FirstRelationshipId);

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(SecondImagePartName, SecondImageText)]);

  const Image        = FDoc.Images[0];
  const ImageContent = ImageText(Image);
  Assert.AreEqual(1, FDoc.ImageCount);
  Assert.AreEqual(SecondImageText, ImageContent);
  Assert.AreEqual('gif', Image.Extension);
  Assert.AreEqual(ExpectedWidth, Image.Width);
  Assert.AreEqual(ExpectedHeight, Image.Height);
end;

procedure TWordImageTests.Images_InParagraphsAndTableCells_FollowDocumentOrder;
begin
  LoadThreeImageDocument;

  const FirstImage  = FDoc.Images[0];
  const SecondImage = FDoc.Images[1];
  const ThirdImage  = FDoc.Images[2];
  Assert.AreEqual(3, FDoc.ImageCount);
  Assert.AreEqual(FirstImagePartName, FirstImage.PartName);
  Assert.AreEqual(SecondImagePartName, SecondImage.PartName);
  Assert.AreEqual(ThirdImagePartName, ThirdImage.PartName);
  Assert.AreEqual('emf', ThirdImage.Extension);
end;

procedure TWordImageTests.Run_WithTextAroundDrawing_KeepsRunOrder;
begin
  const Relationships = ImageRelationship(FirstRelationshipId, FirstImageTarget);
  const Drawing       = DrawingRun(FirstRelationshipId, FirstWidth, FirstHeight);
  const Body          = Format(TextAroundDrawingFormat, [Drawing]);

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(FirstImagePartName, FirstImageText)]);

  const Paragraph  = FDoc.Paragraphs[0];
  const TextBefore = Paragraph.Runs[0];
  const ImageRun   = Paragraph.Runs[1];
  const TextAfter  = Paragraph.Runs[2];
  Assert.AreEqual(3, Paragraph.RunCount);
  Assert.AreEqual('Before', TextBefore.Text);
  Assert.IsTrue(ImageRun.HasImage);
  Assert.AreEqual('After', TextAfter.Text);
  Assert.AreEqual('BeforeAfter', Paragraph.Text);
end;

procedure TWordImageTests.Drawing_WithUnusableRelationship_IsSkipped(const BlipRelationshipId, RelationshipType,
                                                                     Target, TargetMode: string);
begin
  const Relationships = Format(RelationshipXmlFormat,
                               [FirstRelationshipId, RelationshipTypeBase, RelationshipType, Target, TargetMode]);
  const Drawing       = DrawingParagraph(BlipRelationshipId, FirstWidth, FirstHeight);
  const Body          = Drawing + TextParagraphXml;

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(FirstImagePartName, FirstImageText)]);

  const TextParagraph = FDoc.Paragraphs[0];
  Assert.AreEqual(0, FDoc.ImageCount);
  Assert.AreEqual(1, FDoc.ParagraphCount);
  Assert.AreEqual(ExpectedText, TextParagraph.Text);
end;

procedure TWordImageTests.RoundTrip_LoadSaveLoad_KeepsImages;
begin
  LoadThreeImageDocument;
  const Originals: TArray<TWordImage> = [FDoc.Images[0], FDoc.Images[1], FDoc.Images[2]];

  const Saved = TMemoryStream.Create;
  try
    FDoc.SaveToStream(Saved);
    Saved.Position := 0;
    const Reloaded = TWordDocumentFactory.CreateDocument;
    Reloaded.LoadFromStream(Saved);

    const OriginalCount: Integer = Length(Originals);
    Assert.AreEqual(OriginalCount, Reloaded.ImageCount);
    for var Index := 0 to High(Originals) do
    begin
      const Original        = Originals[Index];
      const Image           = Reloaded.Images[Index];
      const OriginalContent = ImageText(Original);
      const ImageContent    = ImageText(Image);
      Assert.AreEqual(OriginalContent, ImageContent);
      Assert.AreEqual(Original.Extension, Image.Extension);
      Assert.AreEqual(Original.Width, Image.Width);
      Assert.AreEqual(Original.Height, Image.Height);
    end;
  finally
    Saved.Free;
  end;
end;

procedure TWordImageTests.RoundTrip_LoadSave_WritesEachImageOnce;
begin
  LoadThreeImageDocument;

  const Saved = TMemoryStream.Create;
  try
    FDoc.SaveToStream(Saved);
    Saved.Position := 0;

    const MediaPartCount = CountMediaParts(Saved);
    Assert.AreEqual(3, MediaPartCount);
  finally
    Saved.Free;
  end;
end;

procedure TWordImageTests.Images_IndexOutOfRange_RaisesArgumentOutOfRange;
begin
  Assert.WillRaise(
    procedure
    begin
      const Image = FDoc.Images[0];
      Assert.IsEmpty(Image.PartName);
    end,
    EArgumentOutOfRangeException);
end;

procedure TWordImageTests.AddImage_OnNewDocument_IsListedWithoutPartName;
begin
  const ImageBytes = TEncoding.UTF8.GetBytes(FirstImageText);
  const Paragraph  = FDoc.AddParagraph;
  const Run        = Paragraph.AddRun('');
  Run.AddImage(ImageBytes, PngExtension, 10, 20);

  const Image        = FDoc.Images[0];
  const ImageContent = ImageText(Image);
  Assert.AreEqual(1, FDoc.ImageCount);
  Assert.AreEqual('', Image.PartName);
  Assert.AreEqual(FirstImageText, ImageContent);
end;

procedure TWordImageTests.LoadFromFile_ImageAboveMaxPartSize_RaisesPartTooLarge;
begin
  WriteDocumentWithTextBeforeLargeImage;

  Assert.WillRaise(
    procedure
    begin
      LoadWithLimits(ImageSizeLimit, NoLimit);
    end,
    EPartTooLarge);
end;

procedure TWordImageTests.LoadFromFile_ImageAboveMaxPackageSize_RaisesPackageTooLarge;
begin
  WriteDocumentWithTextBeforeLargeImage;

  Assert.WillRaise(
    procedure
    begin
      LoadWithLimits(NoLimit, ImageSizeLimit);
    end,
    EPackageTooLarge);
end;

procedure TWordImageTests.LoadThreeImageDocument;
begin
  const Relationships = ImageRelationship(FirstRelationshipId, FirstImageTarget) +
                        ImageRelationship(SecondRelationshipId, SecondImageTarget) +
                        ImageRelationship(ThirdRelationshipId, ThirdImageTarget);
  const VmlInCell     = VmlParagraph(VmlStyle, SecondRelationshipId);
  const Body          = DrawingParagraph(FirstRelationshipId, FirstWidth, FirstHeight) +
                        TableCell(VmlInCell) +
                        DrawingParagraph(ThirdRelationshipId, ThirdWidth, ThirdHeight);

  LoadBodyWithParts(Body, [DocumentRelsPart(Relationships),
                           TTestPart.Create(FirstImagePartName, FirstImageText),
                           TTestPart.Create(SecondImagePartName, SecondImageText),
                           TTestPart.Create(ThirdImagePartName, ThirdImageText)]);
end;

procedure TWordImageTests.LoadBodyWithParts(const BodyXml: string; const Parts: TArray<TTestPart>);
begin
  TTestPackage.WriteDocxWithParts(FTempFile, BodyXml, Parts);
  FDoc.LoadFromFile(FTempFile);
end;

procedure TWordImageTests.WriteDocumentWithTextBeforeLargeImage;
begin
  const Relationships = ImageRelationship(FirstRelationshipId, FirstImageTarget);
  const RelsPart      = DocumentRelsPart(Relationships);
  const Drawing       = DrawingRun(FirstRelationshipId, FirstWidth, FirstHeight);
  const Body          = Format(TextAroundDrawingFormat, [Drawing]);
  const LargeImage    = StringOfChar(FillCharacter, LargeImageLength);
  const ImagePart     = TTestPart.Create(FirstImagePartName, LargeImage);

  TTestPackage.WriteDocxWithParts(FTempFile, Body, [RelsPart, ImagePart]);
end;

procedure TWordImageTests.LoadWithLimits(const MaxPartSize, MaxPackageSize: Int64);
begin
  const Limits = TPackageReadLimits.Create(MaxPartSize, MaxPackageSize);
  FDoc.ReadLimits := Limits;
  FDoc.LoadFromFile(FTempFile);
end;

function TWordImageTests.DocumentRelsPart(const RelationshipsXml: string): TTestPart;
begin
  const Content = Format(RelationshipsXmlFormat, [RelationshipsNs, RelationshipsXml]);
  Result := TTestPart.Create(DocumentRelsPartName, Content);
end;

function TWordImageTests.ImageRelationship(const Id, Target: string): string;
begin
  Result := Format(RelationshipXmlFormat, [Id, RelationshipTypeBase, ImageRelationshipType, Target, InternalTargetMode]);
end;

function TWordImageTests.DrawingParagraph(const RelationshipId: string; const Width, Height: Integer): string;
begin
  const Drawing = DrawingRun(RelationshipId, Width, Height);
  Result := Format(SingleRunParagraphFormat, [Drawing]);
end;

function TWordImageTests.DrawingRun(const RelationshipId: string; const Width, Height: Integer): string;
begin
  Result := Format(DrawingRunFormat, [Width, Height, RelationshipId]);
end;

function TWordImageTests.VmlParagraph(const Style, RelationshipId: string): string;
begin
  Result := Format(VmlParagraphFormat, [Style, RelationshipId]);
end;

function TWordImageTests.TableCell(const CellXml: string): string;
begin
  Result := Format(TableCellFormat, [CellXml]);
end;

function TWordImageTests.ImageText(const Image: TWordImage): string;
begin
  Result := TEncoding.UTF8.GetString(Image.Data);
end;

function TWordImageTests.CountMediaParts(const Stream: TStream): Integer;
begin
  Result := 0;

  const Zip = TZipFile.Create;
  try
    Zip.Open(Stream, zmRead);
    for var EntryName in Zip.FileNames do
    begin
      const IsMedia = EntryName.StartsWith(MediaFolder);
      if IsMedia then
        Inc(Result);
    end;
  finally
    Zip.Free;
  end;
end;

end.
