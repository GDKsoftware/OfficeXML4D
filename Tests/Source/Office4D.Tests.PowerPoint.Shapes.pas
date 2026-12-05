unit Office4D.Tests.PowerPoint.Shapes;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.PowerPoint;

type
  /// <summary>
  /// Shapes as the reader lists them: group transforms mapped to slide
  /// coordinates, graphic frames, connectors, and text boxes and pictures
  /// written in code and read back.
  /// </summary>
  [TestFixture]
  TPowerPointShapeTests = class
  private
    FPresentation: IPowerPointPresentation;
    FTempFile: string;

    procedure LoadSlide(const SlideXml: string);
    function ShapeXml(const Id: Integer; const Name, Transform, Text: string): string;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Group_ScaledChildSpace_MapsChildBoundsToSlide;

    [Test]
    procedure Group_NestedGroups_ComposeTransforms;

    [Test]
    procedure GraphicFrame_WithoutTable_IsOther;

    [Test]
    procedure Connector_IsOtherWithGeometry;

    [Test]
    procedure Placeholder_WithoutType_IsObject;

    [Test]
    procedure Write_TextBoxAndPicture_ReadBackWithBounds;

    [Test]
    procedure Write_SlideSize_ReadsBack;

    [Test]
    procedure LineBreak_InTitle_SeparatesLines;

    [Test]
    procedure LineBreak_InTextBox_IsRunBetweenWords;

    [Test]
    procedure LineBreak_InTableCell_SeparatesLines;

    [Test]
    procedure LineBreak_InNotes_SeparatesLines;

    [Test]
    procedure Write_TitleAndTextBoxWithLineBreak_ReadBackWithLineBreak;

    [Test]
    procedure Save_ReadSlide_WritesEveryShapeOnce;
  end;

implementation

uses
  Office4D.Tests.PackageBuilder;

const
  TinyPng: array[0..7] of Byte = ($89, $50, $4E, $47, $0D, $0A, $1A, $0A);

  TwoLineParagraphs = '<a:p><a:r><a:t>Eerste regel</a:t></a:r><a:br><a:rPr lang="nl-NL"/></a:br>' +
                      '<a:r><a:t>tweede regel</a:t></a:r></a:p>';
  TwoLineText = 'Eerste regel' + sLineBreak + 'tweede regel';

  TitleShapeXml = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>' +
                  '<p:spPr/><p:txBody><a:bodyPr/>%s</p:txBody></p:sp>';
  TextBoxShapeXml = '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
                    '<p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr>' +
                    '<p:txBody><a:bodyPr/>%s</p:txBody></p:sp>';
  BodyShapeXml = '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>' +
                 '<p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Punt</a:t></a:r></a:p></p:txBody></p:sp>';
  TableFrameXml = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
                  '<p:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></p:xfrm>' +
                  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
                  '<a:tbl><a:tr h="10"><a:tc><a:txBody><a:bodyPr/>%s</a:txBody></a:tc></a:tr></a:tbl>' +
                  '</a:graphicData></a:graphic></p:graphicFrame>';
  NotesBodyXml = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>' +
                 '<p:spPr/><p:txBody><a:bodyPr/>%s</p:txBody></p:sp>';

{ TPowerPointShapeTests }

procedure TPowerPointShapeTests.Setup;
begin
  FPresentation := TPowerPointPresentationFactory.CreatePresentation;
  FTempFile := TPath.Combine(TPath.GetTempPath, 'shapes_test_' + TGUID.NewGuid.ToString + '.pptx');
end;

procedure TPowerPointShapeTests.TearDown;
begin
  FPresentation := nil;
  if TFile.Exists(FTempFile) then
    TFile.Delete(FTempFile);
end;

procedure TPowerPointShapeTests.LoadSlide(const SlideXml: string);
begin
  TTestPackage.WritePptx(FTempFile, SlideXml);
  FPresentation.LoadFromFile(FTempFile);
end;

function TPowerPointShapeTests.ShapeXml(const Id: Integer; const Name, Transform, Text: string): string;
begin
  Result := Format('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
                   '<p:spPr>%s</p:spPr>' +
                   '<p:txBody><a:bodyPr/><a:p><a:r><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>',
                   [Id, Name, Transform, Text]);
end;

procedure TPowerPointShapeTests.Group_ScaledChildSpace_MapsChildBoundsToSlide;
begin
  const Child = ShapeXml(3, 'Child', '<a:xfrm><a:off x="200" y="300"/><a:ext cx="100" cy="50"/></a:xfrm>', 'In group');
  LoadSlide('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
            '<p:grpSpPr><a:xfrm><a:off x="1000" y="2000"/><a:ext cx="400" cy="400"/>' +
            '<a:chOff x="100" y="100"/><a:chExt cx="200" cy="400"/></a:xfrm></p:grpSpPr>' +
            Child + '</p:grpSp>');

  const Slide = FPresentation.Slides[0];
  Assert.AreEqual(1, Slide.ShapeCount);

  const Shape = Slide.Shapes[0];
  Assert.AreEqual('In group', Shape.Text);
  Assert.AreEqual<Int64>(1000 + (200 - 100) * 2, Shape.Bounds.X);
  Assert.AreEqual<Int64>(2000 + (300 - 100) * 1, Shape.Bounds.Y);
  Assert.AreEqual<Int64>(200, Shape.Bounds.Width);
  Assert.AreEqual<Int64>(50, Shape.Bounds.Height);
end;

procedure TPowerPointShapeTests.Group_NestedGroups_ComposeTransforms;
begin
  const Child = ShapeXml(4, 'Inner child', '<a:xfrm><a:off x="10" y="10"/><a:ext cx="10" cy="10"/></a:xfrm>', 'Deep');
  const Inner = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
                '<p:grpSpPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="100" cy="100"/>' +
                '<a:chOff x="0" y="0"/><a:chExt cx="50" cy="50"/></a:xfrm></p:grpSpPr>' + Child + '</p:grpSp>';
  const Before = ShapeXml(5, 'Before', '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm>', 'First');
  LoadSlide(Before +
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
            '<p:grpSpPr><a:xfrm><a:off x="1000" y="1000"/><a:ext cx="300" cy="300"/>' +
            '<a:chOff x="0" y="0"/><a:chExt cx="300" cy="300"/></a:xfrm></p:grpSpPr>' + Inner + '</p:grpSp>');

  const Slide = FPresentation.Slides[0];
  Assert.AreEqual(2, Slide.ShapeCount);
  Assert.AreEqual('Before', Slide.Shapes[0].Name);

  const Shape = Slide.Shapes[1];
  Assert.AreEqual('Deep', Shape.Text);
  Assert.AreEqual<Int64>(1000 + 100 + 10 * 2, Shape.Bounds.X);
  Assert.AreEqual<Int64>(20, Shape.Bounds.Width);
end;

procedure TPowerPointShapeTests.GraphicFrame_WithoutTable_IsOther;
begin
  LoadSlide('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
            '<p:xfrm><a:off x="10" y="20"/><a:ext cx="30" cy="40"/></p:xfrm>' +
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic></p:graphicFrame>');

  const Shape = FPresentation.Slides[0].Shapes[0];
  Assert.AreEqual(Ord(TPowerPointShapeKind.Other), Ord(Shape.Kind));
  Assert.IsNull(Shape.Table);
  Assert.AreEqual<Int64>(20, Shape.Bounds.Y);
end;

procedure TPowerPointShapeTests.Connector_IsOtherWithGeometry;
begin
  LoadSlide('<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>' +
            '<p:spPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="7" cy="0"/></a:xfrm></p:spPr></p:cxnSp>');

  const Shape = FPresentation.Slides[0].Shapes[0];
  Assert.AreEqual(Ord(TPowerPointShapeKind.Other), Ord(Shape.Kind));
  Assert.IsTrue(Shape.HasGeometry);
  Assert.AreEqual<Int64>(7, Shape.Bounds.Width);
end;

procedure TPowerPointShapeTests.Placeholder_WithoutType_IsObject;
begin
  LoadSlide('<p:sp><p:nvSpPr><p:cNvPr id="2" name="Content"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>' +
            '<p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Text</a:t></a:r></a:p></p:txBody></p:sp>');

  const Shape = FPresentation.Slides[0].Shapes[0];
  Assert.AreEqual('obj', Shape.PlaceholderType);
  Assert.AreEqual(1, Shape.PlaceholderIndex);
  Assert.IsFalse(Shape.HasGeometry);
end;

procedure TPowerPointShapeTests.Write_TextBoxAndPicture_ReadBackWithBounds;
begin
  var PngBytes: TBytes;
  SetLength(PngBytes, Length(TinyPng));
  Move(TinyPng[0], PngBytes[0], Length(TinyPng));

  const Slide = FPresentation.AddSlide('Title');
  Slide.AddTextBox(TPowerPointBounds.Create(100, 200, 300, 400), 'Box');
  Slide.AddPicture(TPowerPointBounds.Create(500, 600, 700, 800), TPowerPointPicture.Create(PngBytes, 'png'));
  FPresentation.SaveToFile(FTempFile);

  const ReadBack = TPowerPointPresentationFactory.CreatePresentation;
  ReadBack.LoadFromFile(FTempFile);
  const ReadSlide = ReadBack.Slides[0];

  Assert.AreEqual(3, ReadSlide.ShapeCount);
  Assert.AreEqual('Title', ReadSlide.Shapes[0].Text);

  const Box = ReadSlide.Shapes[1];
  Assert.AreEqual(Ord(TPowerPointShapeKind.Text), Ord(Box.Kind));
  Assert.AreEqual('Box', Box.Text);
  Assert.AreEqual<Int64>(100, Box.Bounds.X);
  Assert.AreEqual<Int64>(400, Box.Bounds.Height);

  const Picture = ReadSlide.Shapes[2];
  Assert.AreEqual(Ord(TPowerPointShapeKind.Picture), Ord(Picture.Kind));
  Assert.AreEqual('png', Picture.Picture.Extension);
  Assert.AreEqual<Int64>(Length(TinyPng), Length(Picture.Picture.Data));
  Assert.AreEqual<Int64>(600, Picture.Bounds.Y);
end;

procedure TPowerPointShapeTests.LineBreak_InTitle_SeparatesLines;
begin
  LoadSlide(Format(TitleShapeXml, [TwoLineParagraphs]));

  Assert.AreEqual(TwoLineText, FPresentation.Slides[0].Title);
end;

procedure TPowerPointShapeTests.LineBreak_InTextBox_IsRunBetweenWords;
begin
  LoadSlide(Format(TextBoxShapeXml, [TwoLineParagraphs]));

  const Shape = FPresentation.Slides[0].Shapes[0];
  Assert.AreEqual(TwoLineText, Shape.Text);
  Assert.AreEqual(3, Shape.Paragraphs[0].RunCount);
  Assert.AreEqual(sLineBreak, Shape.Paragraphs[0].Runs[1].Text);
end;

procedure TPowerPointShapeTests.LineBreak_InTableCell_SeparatesLines;
begin
  LoadSlide(Format(TableFrameXml, [TwoLineParagraphs]));

  const Table = FPresentation.Slides[0].Shapes[0].Table;
  Assert.AreEqual(TwoLineText, Table.CellText[0, 0]);
end;

procedure TPowerPointShapeTests.LineBreak_InNotes_SeparatesLines;
begin
  TTestPackage.WritePptxWithNotes(FTempFile, Format(TitleShapeXml, ['<a:p><a:r><a:t>Titel</a:t></a:r></a:p>']),
                                  Format(NotesBodyXml, [TwoLineParagraphs]));
  FPresentation.LoadFromFile(FTempFile);

  Assert.AreEqual(TwoLineText, FPresentation.Slides[0].Notes);
end;

procedure TPowerPointShapeTests.Write_TitleAndTextBoxWithLineBreak_ReadBackWithLineBreak;
begin
  const Slide = FPresentation.AddSlide(TwoLineText);
  Slide.AddTextBox(TPowerPointBounds.Create(1, 2, 3, 4), TwoLineText);
  FPresentation.SaveToFile(FTempFile);

  const ReadBack = TPowerPointPresentationFactory.CreatePresentation;
  ReadBack.LoadFromFile(FTempFile);

  Assert.AreEqual(TwoLineText, ReadBack.Slides[0].Title);
  Assert.AreEqual(TwoLineText, ReadBack.Slides[0].Shapes[1].Text);
end;

procedure TPowerPointShapeTests.Save_ReadSlide_WritesEveryShapeOnce;
begin
  LoadSlide(Format(TitleShapeXml, ['<a:p><a:r><a:t>Titel</a:t></a:r></a:p>']) +
            BodyShapeXml +
            Format(TableFrameXml, ['<a:p><a:r><a:t>Cel</a:t></a:r></a:p>']));
  const Original = FPresentation.Slides[0];
  Assert.AreEqual(3, Original.ShapeCount);

  const SavedFile = TPath.ChangeExtension(FTempFile, '.saved.pptx');
  try
    FPresentation.SaveToFile(SavedFile);

    const ReadBack = TPowerPointPresentationFactory.CreatePresentation;
    ReadBack.LoadFromFile(SavedFile);
    const Saved = ReadBack.Slides[0];

    Assert.AreEqual('Titel', Saved.Title);
    Assert.AreEqual(Original.Text, Saved.Text);
    Assert.AreEqual(2, Saved.ShapeCount);
  finally
    if TFile.Exists(SavedFile) then
      TFile.Delete(SavedFile);
  end;
end;

procedure TPowerPointShapeTests.Write_SlideSize_ReadsBack;
begin
  FPresentation.SlideSize := TPowerPointSlideSize.Standard;
  FPresentation.AddSlide('Title');
  FPresentation.SaveToFile(FTempFile);

  const ReadBack = TPowerPointPresentationFactory.CreatePresentation;
  ReadBack.LoadFromFile(FTempFile);

  Assert.AreEqual<Int64>(9144000, ReadBack.SlideSize.Width);
  Assert.AreEqual<Int64>(6858000, ReadBack.SlideSize.Height);
end;

end.
