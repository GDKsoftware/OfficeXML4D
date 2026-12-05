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
  /// back, so every shape states its own a:xfrm: positions scale from EMU to
  /// a 1920 x 1080 canvas, a 4:3 slide is letterboxed, pictures become data
  /// URIs and placeholders without geometry stay out.
  /// </summary>
  [TestFixture]
  TPowerPointSlideHtmlTests = class
  private
    FPresentation: IPowerPointPresentation;
    FTempFile: string;

    function RenderReadBack(const SlideIndex: Integer): string;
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
    procedure Render_PlaceholderWithoutGeometry_IsLeftOut;

    [Test]
    procedure Render_TextWithMarkup_IsEscaped;
  end;

implementation

const
  TinyPng: array[0..7] of Byte = ($89, $50, $4E, $47, $0D, $0A, $1A, $0A);

  /// 1920 / 12192000: a widescreen slide is 1920 pixels wide, so 914400 EMU
  /// (one inch) is 144 pixels and 685800 EMU is 108.
  OneInch = 914400;
  ThreeQuarterInch = 685800;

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

procedure TPowerPointSlideHtmlTests.Render_AnySlide_IsFullHdDocument;
begin
  FPresentation.AddSlide('Title');

  const Html = RenderReadBack(0);

  Assert.StartsWith('<!DOCTYPE html>', Html);
  Assert.Contains(Html, '.slide{position:relative;width:1920px;height:1080px;');
  Assert.Contains(Html, '<div class="content" style="left:0px;top:0px;width:1920px;height:1080px">');
  Assert.IsTrue(Html.EndsWith('</html>'));
end;

procedure TPowerPointSlideHtmlTests.Render_WidescreenTextBox_PlacesShapeAtScaledPosition;
begin
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(OneInch, ThreeQuarterInch, 6 * OneInch, 2 * ThreeQuarterInch), 'Positioned');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, 'data-kind="text" data-name="TextBox 3" style="left:144px;top:108px;width:864px;height:216px">');
  Assert.Contains(Html, '<span>Positioned</span>');
end;

procedure TPowerPointSlideHtmlTests.Render_StandardSlide_LetterboxesContent;
begin
  FPresentation.SlideSize := TPowerPointSlideSize.Standard;
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(OneInch, OneInch, OneInch, OneInch), 'Four by three');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, '<div class="content" style="left:240px;top:0px;width:1440px;height:1080px">');
  Assert.Contains(Html, 'style="left:144px;top:144px;width:144px;height:144px"');
end;

procedure TPowerPointSlideHtmlTests.Render_Picture_EmbedsDataUriAtPosition;
begin
  var PngBytes: TBytes;
  SetLength(PngBytes, Length(TinyPng));
  Move(TinyPng[0], PngBytes[0], Length(TinyPng));

  const Slide = FPresentation.AddSlide;
  Slide.AddPicture(TPowerPointBounds.Create(2 * OneInch, OneInch, 3 * OneInch, 2 * OneInch), TPowerPointPicture.Create(PngBytes, 'png'));

  const Html = RenderReadBack(0);

  Assert.Contains(Html, 'data-kind="picture" data-name="Picture 3" style="left:288px;top:144px;width:432px;height:288px">');
  Assert.Contains(Html, 'src="data:image/png;base64,iVBORw0KGgo="');
end;

procedure TPowerPointSlideHtmlTests.Render_PlaceholderWithoutGeometry_IsLeftOut;
begin
  const Slide = FPresentation.AddSlide('Layout title');
  Slide.AddParagraph('Layout body');
  Slide.AddTextBox(TPowerPointBounds.Create(0, 0, OneInch, OneInch), 'Own geometry');

  const Html = RenderReadBack(0);

  Assert.DoesNotContain(Html, 'Layout title');
  Assert.DoesNotContain(Html, 'Layout body');
  Assert.Contains(Html, 'Own geometry');
end;

procedure TPowerPointSlideHtmlTests.Render_TextWithMarkup_IsEscaped;
begin
  const Slide = FPresentation.AddSlide;
  Slide.AddTextBox(TPowerPointBounds.Create(0, 0, OneInch, OneInch), 'A <b> & "c"');

  const Html = RenderReadBack(0);

  Assert.Contains(Html, '<span>A &lt;b&gt; &amp; &quot;c&quot;</span>');
end;

end.
