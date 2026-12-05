unit Office4D.Tests.PowerPoint.SlideHtml;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.PowerPoint,
  Office4D.PowerPoint.SlideHtml;

type
  /// <summary>
  /// TPowerPointSlideHtml.Render on decks written by this library and read
  /// back: positions scale from EMU to a 1920 x 1080 canvas, a 4:3 slide is
  /// letterboxed, pictures become data URIs and placeholders without
  /// geometry of their own take the layout's.
  /// </summary>
  [TestFixture]
  TPowerPointSlideHtmlTests = class
  private
    FPresentation: IPowerPointPresentation;
    FTempFile: string;

    function RenderReadBack(const SlideIndex: Integer): string;
    function RenderSlideXml(const SlideXml: string): string;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Render_AnySlide_IsFullHdDocument;

    [Test]
    procedure Render_WidescreenTextBox_PlacesShapeAtScaledPosition;

    [Test]
    procedure Render_StandardSlide_LetterboxesContent;

    [Test]
    procedure Render_Picture_EmbedsDataUriAtPosition;

    [Test]
    procedure Render_PlaceholderWithoutGeometry_TakesLayoutPosition;

    [Test]
    procedure Render_TextWithMarkup_IsEscaped;

    [Test]
    procedure Render_ColorAndFontName_AreStyled;

    [Test]
    procedure Render_ColorAndFontNameWithCss_AreLeftOut;

    [Test]
    procedure Render_LineBreak_BecomesBr;
  end;

implementation

uses
  Office4D.Tests.PackageBuilder;

const
  TinyPng: array[0..7] of Byte = ($89, $50, $4E, $47, $0D, $0A, $1A, $0A);

  /// 1920 / 12192000: a widescreen slide is 1920 pixels wide, so 914400 EMU
  /// (one inch) is 144 pixels and 685800 EMU is 108.
  OneInch = 914400;
  ThreeQuarterInch = 685800;

  StyledTextBoxXml = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
                     '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>' +
                     '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="nl-NL"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>' +
                     '<a:latin typeface="%s"/></a:rPr><a:t>Styled</a:t></a:r></a:p></p:txBody></p:sp>';

{ TPowerPointSlideHtmlTests }

procedure TPowerPointSlideHtmlTests.Setup;
begin
  FPresentation := TPowerPointPresentationFactory.CreatePresentation;
  FTempFile := TPath.Combine(TPath.GetTempPath, 'slidehtml_test_' + TGUID.NewGuid.ToString + '.pptx');
end;

procedure TPowerPointSlideHtmlTests.TearDown;
begin
  FPresentation := nil;
  if TFile.Exists(FTempFile) then
    TFile.Delete(FTempFile);
end;

function TPowerPointSlideHtmlTests.RenderReadBack(const SlideIndex: Integer): string;
begin
  FPresentation.SaveToFile(FTempFile);

  const ReadBack = TPowerPointPresentationFactory.CreatePresentation;
  ReadBack.LoadFromFile(FTempFile);
  Result := TPowerPointSlideHtml.Render(ReadBack, SlideIndex);
end;

function TPowerPointSlideHtmlTests.RenderSlideXml(const SlideXml: string): string;
begin
  TTestPackage.WritePptx(FTempFile, SlideXml);
  FPresentation.LoadFromFile(FTempFile);
  Result := TPowerPointSlideHtml.Render(FPresentation, 0);
end;

procedure TPowerPointSlideHtmlTests.Render_AnySlide_IsFullHdDocument;
begin
  FPresentation.AddSlide('Title');

  const Html = RenderReadBack(0);

  Assert.StartsWith('<!DOCTYPE html>', Html);
  Assert.Contains(Html, '.slide{position:relative;width:1920px;height:1080px;');
  Assert.Contains(Html, '<div class="content" style="left:0px;top:0px;width:1920px;height:1080px;background:#FFFFFF">');
  Assert.IsTrue(Html.EndsWith('</html>'));
end;

procedure TPowerPointSlideHtmlTests.Render_WidescreenTextBox_PlacesShapeAtScaledPosition;
begin
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(OneInch, ThreeQuarterInch, 6 * OneInch, 2 * ThreeQuarterInch), 'Positioned');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, 'data-kind="text" data-name="TextBox 3" style="left:144px;top:108px;width:864px;height:216px');
  Assert.Contains(Html, '<span>Positioned</span>');
end;

procedure TPowerPointSlideHtmlTests.Render_StandardSlide_LetterboxesContent;
begin
  FPresentation.SlideSize := TPowerPointSlideSize.Standard;
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(OneInch, OneInch, OneInch, OneInch), 'Four by three');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, '<div class="content" style="left:240px;top:0px;width:1440px;height:1080px');
  Assert.Contains(Html, 'style="left:144px;top:144px;width:144px;height:144px');
end;

procedure TPowerPointSlideHtmlTests.Render_Picture_EmbedsDataUriAtPosition;
begin
  var PngBytes: TBytes;
  SetLength(PngBytes, Length(TinyPng));
  Move(TinyPng[0], PngBytes[0], Length(TinyPng));

  const Slide = FPresentation.AddSlide;
  Slide.AddPicture(TPowerPointBounds.Create(2 * OneInch, OneInch, 3 * OneInch, 2 * OneInch), TPowerPointPicture.Create(PngBytes, 'png'));

  const Html = RenderReadBack(0);

  Assert.Contains(Html, 'data-kind="picture" data-name="Picture 3" style="left:288px;top:144px;width:432px;height:288px');
  Assert.Contains(Html, 'src="data:image/png;base64,iVBORw0KGgo="');
end;

// The writer's layout places the title at 838200, 365125 (EMU) and the body
// at 838200, 1825625; 1920 / 12192000 scales those to 132, 57.5 and 287.5.
procedure TPowerPointSlideHtmlTests.Render_PlaceholderWithoutGeometry_TakesLayoutPosition;
begin
  const Slide = FPresentation.AddSlide('Layout title');
  Slide.AddParagraph('Layout body');
  Slide.AddTextBox(TPowerPointBounds.Create(0, 0, OneInch, OneInch), 'Own geometry');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, 'data-name="Title 1" style="left:132px;');
  Assert.Contains(Html, 'data-name="Content 2" style="left:132px;');
  Assert.Contains(Html, '<span>Layout title</span>');
  Assert.Contains(Html, '<span>Layout body</span>');
  Assert.Contains(Html, 'Own geometry');
end;

procedure TPowerPointSlideHtmlTests.Render_TextWithMarkup_IsEscaped;
begin
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(0, 0, OneInch, OneInch), 'A <b> & "c"');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, '<span>A &lt;b&gt; &amp; &quot;c&quot;</span>');
end;

procedure TPowerPointSlideHtmlTests.Render_ColorAndFontName_AreStyled;
begin
  const Html = RenderSlideXml(Format(StyledTextBoxXml, ['1F4E79', 'Segoe UI']));

  Assert.Contains(Html, '<span style="color:#1F4E79;font-family:''Segoe UI'',sans-serif;">Styled</span>');
end;

procedure TPowerPointSlideHtmlTests.Render_ColorAndFontNameWithCss_AreLeftOut;
begin
  const Color = '000;background:url(http://evil.example/c)';
  const FontName = 'x'';background-image:url(http://evil.example/f);font-family:''y';

  const Html = RenderSlideXml(Format(StyledTextBoxXml, [Color, FontName]));

  Assert.DoesNotContain(Html, 'url(');
  Assert.DoesNotContain(Html, 'evil.example');
  Assert.Contains(Html, '<span>Styled</span>');
end;

procedure TPowerPointSlideHtmlTests.Render_LineBreak_BecomesBr;
begin
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(0, 0, OneInch, OneInch), 'Eerste' + sLineBreak + 'tweede');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, '<span>Eerste</span><span><br></span><span>tweede</span>');
end;

end.
