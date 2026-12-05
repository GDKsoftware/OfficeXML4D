unit Office4D.Tests.PowerPoint.SampleFidelity;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.PowerPoint,
  Office4D.PowerPoint.SlideHtml,
  Office4D.Tests.Samples;

type
  /// <summary>
  /// Slide HTML of decks PowerPoint saved itself: the sample deck at 16:9 and
  /// 4:3 (Office theme, placeholders without own position) and a deck on the
  /// Ion design (dark colour map, a background from the theme's style
  /// matrix, master graphics, a chart and a SmartArt diagram). Positions are
  /// checked against the layout and master placeholders of those files,
  /// scaled from EMU to 1920 pixels wide.
  /// </summary>
  [TestFixture]
  TPowerPointSampleFidelityTests = class(TOffice4DTests)
  private
    FDeck: IPowerPointPresentation;
    FThemed: IPowerPointPresentation;

    function LoadDeck(const FileName: string): IPowerPointPresentation;
    function FindShape(const Slide: IPowerPointSlide; const Name: string): IPowerPointShape;
    function ScaledBox(const X, Y, Width, Height: Int64): string;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure TitleSlide_TitleBox_IsLayoutPlaceholderScaled;

    [Test]
    procedure ContentSlide_TitleAndBody_TakeMasterPlaceholderWhenLayoutStatesNone;

    [Test]
    procedure ContentSlide_BodyFontSize_ComesFromMasterTextStylePerLevel;

    [Test]
    procedure ThemedDeck_SecondLevel_TakesSecondLevelSize;

    [Test]
    procedure ThemedDeck_SchemeColors_ResolveThroughThemeAndColorMap;

    [Test]
    procedure SampleDeck_Background_ComesFromMasterReference;

    [Test]
    procedure ThemedDeck_Backgrounds_ComeFromSlideLayoutOrMaster;

    [Test]
    procedure StandardDeck_Slide_IsLetterboxed;

    [Test]
    procedure SampleDeck_Table_RendersAsHtmlTable;

    [Test]
    procedure StandardDeck_TableText_TakesMasterOtherStyle;

    [Test]
    procedure ThemedDeck_Chart_RendersAsPlaceholderWithWarning;

    [Test]
    procedure ThemedDeck_SmartArt_RendersAsPlaceholderWithWarning;

    [Test]
    procedure ThemedDeck_MasterGraphics_RenderBehindSlideShapes;

    [Test]
    procedure ThemedDeck_Subtitle_IsInAllCapitals;
  end;

implementation

uses
  DUnitX.Exceptions;

const
  SampleFolder = 'PowerPoint';
  WidescreenSample = 'sections_table_picture_group_notes.pptx';
  StandardSample = 'sections_table_picture_group_notes_4x3.pptx';
  ThemedSample = 'theme_layout_chart_smartart.pptx';
  CanvasWidth = 1920;

  TitleSlide = 0;
  ContentSlide = 1;
  TableSlide = 2;

  ThemedContentSlide = 1;
  ThemedTableSlide = 3;
  ThemedChartSlide = 4;
  ThemedSmartArtSlide = 5;
  ThemedOwnBackgroundSlide = 7;
  ThemedSectionHeaderSlide = 8;

  /// slideLayout1.xml of the sample deck places the centred title at
  /// 1524000, 1122363 with a size of 9144000 x 2387600; slideMaster1.xml
  /// places the title at 838200, 365125 (10515600 x 1325563) and the body at
  /// 838200, 1825625 (10515600 x 4351338).
  LayoutTitleX = 1524000;
  LayoutTitleY = 1122363;
  LayoutTitleWidth = 9144000;
  LayoutTitleHeight = 2387600;
  MasterTitleX = 838200;
  MasterTitleY = 365125;
  MasterTitleWidth = 10515600;
  MasterTitleHeight = 1325563;
  MasterBodyY = 1825625;
  MasterBodyHeight = 4351338;

{ TPowerPointSampleFidelityTests }

procedure TPowerPointSampleFidelityTests.Setup;
begin
  FDeck := LoadDeck(WidescreenSample);
  FThemed := LoadDeck(ThemedSample);
end;

procedure TPowerPointSampleFidelityTests.TearDown;
begin
  FThemed := nil;
  FDeck := nil;
end;

function TPowerPointSampleFidelityTests.LoadDeck(const FileName: string): IPowerPointPresentation;
begin
  const SamplePath = TPath.Combine(TPath.Combine(GetSamplesPath, SampleFolder), FileName);
  Result := TPowerPointPresentationFactory.CreatePresentation;
  Result.LoadFromFile(SamplePath);
end;

function TPowerPointSampleFidelityTests.FindShape(const Slide: IPowerPointSlide; const Name: string): IPowerPointShape;
begin
  for var Index := 0 to Slide.ShapeCount - 1 do
  begin
    if Slide.Shapes[Index].Name = Name then
      Exit(Slide.Shapes[Index]);
  end;
  raise ETestFailure.CreateFmt('No shape named "%s"', [Name]);
end;

function TPowerPointSampleFidelityTests.ScaledBox(const X, Y, Width, Height: Int64): string;
begin
  const Scale = CanvasWidth / FDeck.SlideSize.Width;
  Result := Format('style="left:%dpx;top:%dpx;width:%dpx;height:%dpx',
                   [Round(X * Scale), Round(Y * Scale), Round(Width * Scale), Round(Height * Scale)]);
end;

procedure TPowerPointSampleFidelityTests.TitleSlide_TitleBox_IsLayoutPlaceholderScaled;
begin
  const Title = FindShape(FDeck.Slides[TitleSlide], 'Title 1');

  const Html = TPowerPointSlideHtml.Render(FDeck, TitleSlide);

  Assert.IsFalse(Title.HasGeometry);
  Assert.AreEqual<Int64>(LayoutTitleX, Title.Bounds.X);
  Assert.AreEqual<Int64>(LayoutTitleY, Title.Bounds.Y);
  Assert.AreEqual<Int64>(LayoutTitleWidth, Title.Bounds.Width);
  Assert.AreEqual<Int64>(LayoutTitleHeight, Title.Bounds.Height);
  Assert.Contains(Html, 'data-name="Title 1" ' + ScaledBox(LayoutTitleX, LayoutTitleY, LayoutTitleWidth, LayoutTitleHeight));
  Assert.Contains(Html, 'data-name="Title 1" style="left:240px;top:177px;width:1440px;height:376px');
end;

procedure TPowerPointSampleFidelityTests.ContentSlide_TitleAndBody_TakeMasterPlaceholderWhenLayoutStatesNone;
begin
  const Slide = FDeck.Slides[ContentSlide];
  const Title = FindShape(Slide, 'Title 1');
  const Body = FindShape(Slide, 'Text Placeholder 2');

  const Html = TPowerPointSlideHtml.Render(FDeck, ContentSlide);

  Assert.AreEqual<Int64>(MasterTitleX, Title.Bounds.X);
  Assert.AreEqual<Int64>(MasterTitleY, Title.Bounds.Y);
  Assert.AreEqual<Int64>(MasterTitleWidth, Title.Bounds.Width);
  Assert.AreEqual<Int64>(MasterTitleHeight, Title.Bounds.Height);
  Assert.AreEqual<Int64>(MasterBodyY, Body.Bounds.Y);
  Assert.AreEqual<Int64>(MasterBodyHeight, Body.Bounds.Height);
  Assert.Contains(Html, 'data-name="Title 1" style="left:132px;top:');
  Assert.Contains(Html, 'width:1656px;height:209px');
end;

// The master's body style gives 28 point on the first level: 28 x 12700 EMU
// is 56 pixels at 1920 / 12192000.
procedure TPowerPointSampleFidelityTests.ContentSlide_BodyFontSize_ComesFromMasterTextStylePerLevel;
begin
  const Body = FindShape(FDeck.Slides[ContentSlide], 'Text Placeholder 2');

  const Html = TPowerPointSlideHtml.Render(FDeck, ContentSlide);

  for var Index := 0 to Body.ParagraphCount - 1 do
  begin
    Assert.AreEqual(0, Body.Paragraphs[Index].IndentLevel);
    Assert.AreEqual(Double(28), Body.Paragraphs[Index].Runs[0].Style.FontSize, 0.001);
  end;
  Assert.AreEqual(Ord(TPowerPointBulletKind.Character), Ord(Body.Paragraphs[0].Format.BulletKind));
  Assert.Contains(Html, 'font-size:56px');
end;

// Ion's body style: 20 point on level 1, 18 point on level 2.
procedure TPowerPointSampleFidelityTests.ThemedDeck_SecondLevel_TakesSecondLevelSize;
begin
  const Body = FindShape(FThemed.Slides[ThemedContentSlide], 'Text Placeholder 2');

  Assert.AreEqual(Double(20), Body.Paragraphs[0].Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(1, Body.Paragraphs[1].IndentLevel);
  Assert.AreEqual(Double(18), Body.Paragraphs[1].Runs[0].Style.FontSize, 0.001);
  Assert.Contains(TPowerPointSlideHtml.Render(FThemed, ThemedContentSlide), 'font-size:36px');
end;

// Ion maps tx1 to lt1 and tx2 to lt2: titles (tx2) are EBEBEB and body
// text (tx1) is white; a run in accent2 is the theme's accent2, EA6312.
procedure TPowerPointSampleFidelityTests.ThemedDeck_SchemeColors_ResolveThroughThemeAndColorMap;
begin
  const Slide = FThemed.Slides[ThemedContentSlide];
  const Title = FindShape(Slide, 'Title 1');
  const Body = FindShape(Slide, 'Text Placeholder 2');
  const Emphasis = Body.Paragraphs[2];

  const Html = TPowerPointSlideHtml.Render(FThemed, ThemedContentSlide);

  Assert.AreEqual('EBEBEB', Title.Paragraphs[0].Runs[0].Style.Color);
  Assert.AreEqual('FFFFFF', Body.Paragraphs[0].Runs[0].Style.Color);
  Assert.AreEqual('nadruk', Emphasis.Runs[2].Text);
  Assert.AreEqual('EA6312', Emphasis.Runs[2].Style.Color);
  Assert.IsTrue(Emphasis.Runs[1].Style.Bold);
  Assert.Contains(Html, '<span style="color:#EA6312;">nadruk</span>');
  Assert.Contains(Html, 'color:#EBEBEB');
end;

procedure TPowerPointSampleFidelityTests.SampleDeck_Background_ComesFromMasterReference;
begin
  const Background = FDeck.Slides[TitleSlide].Background;

  Assert.AreEqual(Ord(TPowerPointFillKind.Solid), Ord(Background.Kind));
  Assert.AreEqual('FFFFFF', Background.Color);
  Assert.Contains(TPowerPointSlideHtml.Render(FDeck, TitleSlide), 'height:1080px;background:#FFFFFF">');
end;

procedure TPowerPointSampleFidelityTests.ThemedDeck_Backgrounds_ComeFromSlideLayoutOrMaster;
begin
  const Own = FThemed.Slides[ThemedOwnBackgroundSlide].Background;
  const FromLayout = FThemed.Slides[ThemedSectionHeaderSlide].Background;
  const FromMaster = FThemed.Slides[ThemedContentSlide].Background;

  Assert.AreEqual('403020', Own.Color);
  Assert.AreEqual('1E3A5A', FromLayout.Color, 'The section header layout states its own background');
  Assert.AreEqual(Ord(TPowerPointFillKind.Picture), Ord(FromMaster.Kind), 'Ion''s master points at a picture fill style');
  Assert.IsTrue(Length(FromMaster.Picture.Data) > 0);
  Assert.IsFalse(FromMaster.DuotoneDark.IsEmpty);
  Assert.Contains(TPowerPointSlideHtml.Render(FThemed, ThemedSectionHeaderSlide), 'background:#1E3A5A');
  Assert.Contains(TPowerPointSlideHtml.Render(FThemed, ThemedContentSlide), '<feColorMatrix type="matrix"');
end;

procedure TPowerPointSampleFidelityTests.StandardDeck_Slide_IsLetterboxed;
begin
  const Standard = LoadDeck(StandardSample);

  const Html = TPowerPointSlideHtml.Render(Standard, ContentSlide);

  Assert.Contains(Html, '.slide{position:relative;width:1920px;height:1080px;');
  Assert.Contains(Html, '<div class="content" style="left:240px;top:0px;width:1440px;height:1080px');
  Assert.Contains(Html, 'data-name="Title 1" style="left:');
  Assert.Contains(Html, 'Waarom dit boek');
end;

procedure TPowerPointSampleFidelityTests.SampleDeck_Table_RendersAsHtmlTable;
begin
  const Html = TPowerPointSlideHtml.Render(FDeck, TableSlide);

  Assert.Contains(Html, 'data-kind="table" data-name="Table 2"');
  Assert.Contains(Html, '<table><colgroup>');
  Assert.Contains(Html, '<span>Minuten</span>');
  Assert.Contains(Html, 'background:#156082', 'The first row of Medium Style 2 is accent1');
  Assert.Contains(Html, 'font-weight:bold');

  const Table = FindShape(FThemed.Slides[ThemedTableSlide], 'Table 2').Table;
  Assert.AreEqual('Woorden', Table.Cells[0, 2].Text);
  Assert.AreEqual('B01513', Table.Cells[0, 0].Fill.Color, 'Ion''s accent1');
end;

// Resizing the deck to 4:3 scaled the master's other style to 13.5 point
// but left the presentation's default text style at 18; table text follows
// the master, as PowerPoint draws it.
procedure TPowerPointSampleFidelityTests.StandardDeck_TableText_TakesMasterOtherStyle;
begin
  const Standard = LoadDeck(StandardSample);
  const Table = FindShape(Standard.Slides[TableSlide], 'Table 2').Table;
  const TextBox = FindShape(Standard.Slides[3], 'Vak A');

  Assert.AreEqual(13.5, Table.Cells[1, 0].Paragraphs[0].Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(Double(18), TextBox.Paragraphs[0].Runs[0].Style.FontSize, 0.001);
end;

procedure TPowerPointSampleFidelityTests.ThemedDeck_Chart_RendersAsPlaceholderWithWarning;
begin
  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  const Html = TPowerPointSlideHtml.Render(FThemed, ThemedChartSlide, Warnings);

  Assert.AreEqual<Integer>(1, Length(Warnings));
  Assert.AreEqual(Ord(TPowerPointShapeKind.Chart), Ord(Warnings[0].Kind));
  Assert.AreEqual('Grafiek minuten', Warnings[0].ShapeName);
  Assert.Contains(Html, 'class="shape placeholder" data-kind="chart" data-name="Grafiek minuten"');
end;

procedure TPowerPointSampleFidelityTests.ThemedDeck_SmartArt_RendersAsPlaceholderWithWarning;
begin
  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  const Html = TPowerPointSlideHtml.Render(FThemed, ThemedSmartArtSlide, Warnings);

  Assert.AreEqual<Integer>(1, Length(Warnings));
  Assert.AreEqual(Ord(TPowerPointShapeKind.Diagram), Ord(Warnings[0].Kind));
  Assert.Contains(Html, 'data-kind="diagram" data-name="Stappen"');
end;

procedure TPowerPointSampleFidelityTests.ThemedDeck_MasterGraphics_RenderBehindSlideShapes;
begin
  const Slide = FThemed.Slides[ThemedContentSlide];

  const Html = TPowerPointSlideHtml.Render(FThemed, ThemedContentSlide);

  Assert.IsTrue(Slide.InheritedShapeCount > 0, 'Ion''s master has pictures and shapes of its own');
  const MasterShape = Html.IndexOf(Format('data-name="%s"', [Slide.InheritedShapes[0].Name]));
  const SlideTitle = Html.IndexOf('data-name="Title 1"');
  Assert.IsTrue(MasterShape >= 0);
  Assert.IsTrue(MasterShape < SlideTitle, 'Master graphics come first, so they are drawn below');
  Assert.AreEqual(0, FDeck.Slides[ContentSlide].InheritedShapeCount, 'The Office theme master has only placeholders');
end;

procedure TPowerPointSampleFidelityTests.ThemedDeck_Subtitle_IsInAllCapitals;
begin
  const Subtitle = FindShape(FThemed.Slides[TitleSlide], 'Subtitle 2');

  Assert.AreEqual(Ord(TPowerPointCapitals.All), Ord(Subtitle.Paragraphs[0].Runs[0].Style.Capitals));
  Assert.Contains(TPowerPointSlideHtml.Render(FThemed, TitleSlide), 'text-transform:uppercase');
end;

end.
