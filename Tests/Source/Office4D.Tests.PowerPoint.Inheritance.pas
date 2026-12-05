unit Office4D.Tests.PowerPoint.Inheritance;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.PowerPoint,
  Office4D.Tests.PackageBuilder;

type
  /// <summary>
  /// What a slide shape inherits from its slide layout, slide master and
  /// theme, on decks that state each level explicitly: placeholder
  /// geometry by idx and type, text formatting per level through list
  /// styles and the master text styles, scheme colours through the colour
  /// map, backgrounds, style references and the master's own graphics.
  /// </summary>
  [TestFixture]
  TPowerPointInheritanceTests = class
  private
    FFileName: string;
    FDeck: TTestDeck;

    function ReadSlide: IPowerPointSlide;
    function ShapeNamed(const Slide: IPowerPointSlide; const Name: string): IPowerPointShape;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Placeholder_WithIndex_TakesLayoutGeometryOfThatIndex;

    [Test]
    procedure Placeholder_LayoutWithoutGeometry_TakesMasterGeometryOfType;

    [Test]
    procedure Placeholder_CenteredTitle_TakesMasterTitleGeometry;

    [Test]
    procedure Placeholder_OwnGeometry_WinsOverLayout;

    [Test]
    procedure BodyText_EachLevel_TakesSizeFromMasterBodyStyle;

    [Test]
    procedure BodyText_LayoutListStyle_WinsOverMasterBodyStyle;

    [Test]
    procedure BodyText_RunProperties_WinOverInheritedStyle;

    [Test]
    procedure TitleText_ThemeFontAndAlignment_FromMasterTitleStyle;

    [Test]
    procedure SchemeColor_ColorMap_MapsTextColorToTheme;

    [Test]
    procedure SchemeColor_SlideOverride_ChangesTheMapping;

    [Test]
    procedure TextBox_NoPlaceholder_StartsFromDefaultTextStyle;

    [Test]
    procedure Bullet_MasterBodyStyle_GivesCharacterAndHangingIndent;

    [Test]
    procedure Background_SlideWithout_TakesLayoutBackground;

    [Test]
    procedure Background_SlideAndLayoutWithout_TakesMasterReference;

    [Test]
    procedure Background_OwnBackground_WinsOverLayout;

    [Test]
    procedure ShapeStyle_FillAndFontReferences_ResolveThroughTheme;

    [Test]
    procedure ShapeFormat_RotationAnchorAndInsets_AreRead;

    [Test]
    procedure MasterGraphics_ShowBehindSlide_WithoutPlaceholders;

    [Test]
    procedure MasterGraphics_SlideHidesThem_AreNotInherited;

    [Test]
    procedure HiddenShape_IsLeftOut;

    [Test]
    procedure Table_Style_GivesHeaderFillBoldTextAndSideBorders;

    [Test]
    procedure Gradient_StopsWithAlpha_AreSortedWithOpacity;
  end;

implementation

uses
  DUnitX.Exceptions;

const
  ColorBlack = '000000';
  ColorWhite = 'FFFFFF';
  ColorAccent1 = '4472C4';
  ColorAccent2 = 'ED7D31';
  ColorDark2 = '44546A';

  MasterTitleXml =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Master Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="300" cy="400"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="b" lIns="0"/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';

  MasterBodyXml =
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Master Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="1000" y="2000"/><a:ext cx="3000" cy="4000"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';

  MasterLogoXml =
    '<p:sp><p:nvSpPr><p:cNvPr id="9" name="Logo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="10" y="10"/><a:ext cx="20" cy="20"/></a:xfrm><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr></p:sp>';

  MasterTextStylesXml =
    '<p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill>' +
    '<a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>' +
    '<p:bodyStyle>' +
    '<a:lvl1pPr marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="' + #$2022 + '"/>' +
    '<a:defRPr sz="3200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>' +
    '<a:lvl2pPr marL="685800" indent="-228600"><a:buChar char="-"/><a:defRPr sz="2400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl2pPr>' +
    '<a:lvl3pPr marL="1143000" indent="-228600"><a:buNone/><a:defRPr sz="2000"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl3pPr>' +
    '</p:bodyStyle>' +
    '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1000"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:otherStyle>';

  LayoutTitleXml =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Layout Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';

  LayoutBodyXml =
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Layout Body"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';

  LayoutSideXml =
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Layout Side"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="13"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="7000" y="8000"/><a:ext cx="900" cy="600"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1400"/></a:lvl1pPr></a:lstStyle>' +
    '<a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';

  SlideTitleFormat =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="%s"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="nl-NL"/><a:t>Titel</a:t></a:r></a:p></p:txBody></p:sp>';

  SlideBodyFormat =
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="%d"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>' +
    '<a:p><a:r><a:rPr lang="nl-NL"/><a:t>Een</a:t></a:r></a:p>' +
    '<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="nl-NL"/><a:t>Twee</a:t></a:r></a:p>' +
    '<a:p><a:pPr lvl="2"/><a:r><a:rPr lang="nl-NL"/><a:t>Drie</a:t></a:r></a:p>' +
    '</p:txBody></p:sp>';

  SolidBackgroundFormat = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';

{ TPowerPointInheritanceTests }

procedure TPowerPointInheritanceTests.Setup;
begin
  FFileName := TPath.Combine(TPath.GetTempPath, 'inheritance_' + TGUID.NewGuid.ToString + '.pptx');
  FDeck := TTestDeck.Create;
  FDeck.MasterShapes := MasterTitleXml + MasterBodyXml;
  FDeck.MasterTextStyles := MasterTextStylesXml;
  FDeck.LayoutShapes := LayoutTitleXml + LayoutBodyXml + LayoutSideXml;
end;

procedure TPowerPointInheritanceTests.TearDown;
begin
  if TFile.Exists(FFileName) then
    TFile.Delete(FFileName);
end;

function TPowerPointInheritanceTests.ReadSlide: IPowerPointSlide;
begin
  TTestPackage.WriteDeck(FFileName, FDeck);
  const Presentation = TPowerPointPresentationFactory.CreatePresentation;
  Presentation.LoadFromFile(FFileName);
  Result := Presentation.Slides[0];
end;

function TPowerPointInheritanceTests.ShapeNamed(const Slide: IPowerPointSlide; const Name: string): IPowerPointShape;
begin
  for var Index := 0 to Slide.ShapeCount - 1 do
  begin
    if Slide.Shapes[Index].Name = Name then
      Exit(Slide.Shapes[Index]);
  end;
  raise ETestFailure.CreateFmt('No shape named "%s"', [Name]);
end;

procedure TPowerPointInheritanceTests.Placeholder_WithIndex_TakesLayoutGeometryOfThatIndex;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [13]);

  const Shape = ShapeNamed(ReadSlide, 'Body');

  Assert.IsFalse(Shape.HasGeometry);
  Assert.IsTrue(Shape.HasBounds);
  Assert.AreEqual<Int64>(7000, Shape.Bounds.X);
  Assert.AreEqual<Int64>(8000, Shape.Bounds.Y);
  Assert.AreEqual<Int64>(900, Shape.Bounds.Width);
  Assert.AreEqual<Int64>(600, Shape.Bounds.Height);
end;

procedure TPowerPointInheritanceTests.Placeholder_LayoutWithoutGeometry_TakesMasterGeometryOfType;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [1]);

  const Shape = ShapeNamed(ReadSlide, 'Body');

  Assert.IsTrue(Shape.HasBounds);
  Assert.AreEqual<Int64>(1000, Shape.Bounds.X);
  Assert.AreEqual<Int64>(2000, Shape.Bounds.Y);
  Assert.AreEqual<Int64>(3000, Shape.Bounds.Width);
  Assert.AreEqual<Int64>(4000, Shape.Bounds.Height);
end;

procedure TPowerPointInheritanceTests.Placeholder_CenteredTitle_TakesMasterTitleGeometry;
begin
  FDeck.LayoutShapes := '';
  FDeck.SlideShapes := Format(SlideTitleFormat, ['ctrTitle']);

  const Shape = ShapeNamed(ReadSlide, 'Title');

  Assert.IsTrue(Shape.HasBounds);
  Assert.AreEqual<Int64>(100, Shape.Bounds.X);
  Assert.AreEqual<Int64>(400, Shape.Bounds.Height);
end;

procedure TPowerPointInheritanceTests.Placeholder_OwnGeometry_WinsOverLayout;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [13]).Replace('<p:spPr/>',
    '<p:spPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="7" cy="8"/></a:xfrm></p:spPr>');

  const Shape = ShapeNamed(ReadSlide, 'Body');

  Assert.IsTrue(Shape.HasGeometry);
  Assert.AreEqual<Int64>(5, Shape.Bounds.X);
  Assert.AreEqual<Int64>(8, Shape.Bounds.Height);
end;

procedure TPowerPointInheritanceTests.BodyText_EachLevel_TakesSizeFromMasterBodyStyle;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [1]);

  const Shape = ShapeNamed(ReadSlide, 'Body');

  Assert.AreEqual(Double(32), Shape.Paragraphs[0].Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(Double(24), Shape.Paragraphs[1].Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(Double(20), Shape.Paragraphs[2].Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(Double(24), Shape.Paragraphs[1].Format.TextStyle.FontSize, 0.001);
  Assert.AreEqual(0, Shape.Paragraphs[0].Runs[0].FontSize, 'The run states no size of its own');
end;

procedure TPowerPointInheritanceTests.BodyText_LayoutListStyle_WinsOverMasterBodyStyle;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [13]);

  const Shape = ShapeNamed(ReadSlide, 'Body');

  Assert.AreEqual(Double(14), Shape.Paragraphs[0].Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(Ord(TPowerPointTextAlignment.Right), Ord(Shape.Paragraphs[0].Format.Alignment));
  Assert.AreEqual(Double(24), Shape.Paragraphs[1].Runs[0].Style.FontSize, 0.001, 'Level 2 is not in the layout list style');
end;

procedure TPowerPointInheritanceTests.BodyText_RunProperties_WinOverInheritedStyle;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [1]).Replace('<a:rPr lang="nl-NL"/><a:t>Een',
    '<a:rPr lang="nl-NL" sz="1200" b="1"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:rPr><a:t>Een');

  const Run = ShapeNamed(ReadSlide, 'Body').Paragraphs[0].Runs[0];

  Assert.AreEqual(Double(12), Run.Style.FontSize, 0.001);
  Assert.IsTrue(Run.Style.Bold);
  Assert.AreEqual('00FF00', Run.Style.Color);
  Assert.AreEqual('Minor Font', Run.Style.FontName);
end;

procedure TPowerPointInheritanceTests.TitleText_ThemeFontAndAlignment_FromMasterTitleStyle;
begin
  FDeck.SlideShapes := Format(SlideTitleFormat, ['title']);

  const Shape = ShapeNamed(ReadSlide, 'Title');
  const Paragraph = Shape.Paragraphs[0];

  Assert.AreEqual('Major Font', Paragraph.Runs[0].Style.FontName);
  Assert.AreEqual(Double(44), Paragraph.Runs[0].Style.FontSize, 0.001);
  Assert.AreEqual(Ord(TPowerPointTextAlignment.Center), Ord(Paragraph.Format.Alignment));
  Assert.AreEqual(ColorDark2, Paragraph.Runs[0].Style.Color, 'tx2 maps to dk2');
end;

procedure TPowerPointInheritanceTests.SchemeColor_ColorMap_MapsTextColorToTheme;
begin
  FDeck.MasterColorMap := '<p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent2" accent2="accent2" accent3="accent3"' +
                          ' accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
  FDeck.SlideShapes := Format(SlideBodyFormat, [1]).Replace('<a:rPr lang="nl-NL"/><a:t>Twee',
    '<a:rPr lang="nl-NL"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr><a:t>Twee');

  const Shape = ShapeNamed(ReadSlide, 'Body');

  Assert.AreEqual(ColorWhite, Shape.Paragraphs[0].Runs[0].Style.Color, 'tx1 maps to lt1');
  Assert.AreEqual(ColorAccent2, Shape.Paragraphs[1].Runs[0].Style.Color, 'accent1 maps to accent2');
end;

procedure TPowerPointInheritanceTests.SchemeColor_SlideOverride_ChangesTheMapping;
begin
  FDeck.SlideColorMapOverride := '<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1"' +
                                 ' accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6"' +
                                 ' hlink="hlink" folHlink="folHlink"/>';
  FDeck.MasterBackground := '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>';
  FDeck.SlideShapes := Format(SlideBodyFormat, [1]);

  const Slide = ReadSlide;

  Assert.AreEqual(ColorWhite, ShapeNamed(Slide, 'Body').Paragraphs[0].Runs[0].Style.Color);
  Assert.AreEqual(ColorBlack, Slide.Background.Color, 'bg1 maps to dk1 on this slide');
end;

procedure TPowerPointInheritanceTests.TextBox_NoPlaceholder_StartsFromDefaultTextStyle;
begin
  FDeck.DefaultTextStyle := '<a:lvl1pPr><a:defRPr sz="2800"/></a:lvl1pPr>';
  FDeck.SlideShapes := '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
                       '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr>' +
                       '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Los</a:t></a:r></a:p></p:txBody></p:sp>';

  const Run = ShapeNamed(ReadSlide, 'Box').Paragraphs[0].Runs[0];

  Assert.AreEqual(Double(28), Run.Style.FontSize, 0.001, 'The default text style wins over the master other style');
  Assert.AreEqual(ColorBlack, Run.Style.Color, 'The master other style gives tx1');
end;

procedure TPowerPointInheritanceTests.Bullet_MasterBodyStyle_GivesCharacterAndHangingIndent;
begin
  FDeck.SlideShapes := Format(SlideBodyFormat, [1]);

  const Shape = ShapeNamed(ReadSlide, 'Body');
  const First = Shape.Paragraphs[0].Format;
  const Second = Shape.Paragraphs[1].Format;
  const Third = Shape.Paragraphs[2].Format;

  Assert.IsFalse(Shape.Paragraphs[0].Bullet, 'The paragraph states no bullet itself');
  Assert.AreEqual(Ord(TPowerPointBulletKind.Character), Ord(First.BulletKind));
  Assert.AreEqual(#$2022, First.BulletChar);
  Assert.AreEqual<Int64>(228600, First.MarginLeft);
  Assert.AreEqual<Int64>(-228600, First.Indent);
  Assert.AreEqual('-', Second.BulletChar);
  Assert.AreEqual(Ord(TPowerPointBulletKind.None), Ord(Third.BulletKind));
end;

procedure TPowerPointInheritanceTests.Background_SlideWithout_TakesLayoutBackground;
begin
  FDeck.LayoutBackground := Format(SolidBackgroundFormat, ['112233']);
  FDeck.MasterBackground := Format(SolidBackgroundFormat, ['445566']);

  const Background = ReadSlide.Background;

  Assert.AreEqual(Ord(TPowerPointFillKind.Solid), Ord(Background.Kind));
  Assert.AreEqual('112233', Background.Color);
end;

procedure TPowerPointInheritanceTests.Background_SlideAndLayoutWithout_TakesMasterReference;
begin
  FDeck.MasterBackground := '<p:bg><p:bgRef idx="1002"><a:schemeClr val="accent1"/></p:bgRef></p:bg>';

  const Background = ReadSlide.Background;

  Assert.AreEqual(Ord(TPowerPointFillKind.Gradient), Ord(Background.Kind), 'idx 1002 is the second background fill style');
  Assert.AreEqual<Integer>(2, Length(Background.Stops));
  Assert.AreEqual(ColorAccent1, Background.Stops[0].Color, 'phClr is the colour of the reference');
  Assert.AreEqual(Double(90), Background.Angle, 0.001);
end;

procedure TPowerPointInheritanceTests.Background_OwnBackground_WinsOverLayout;
begin
  FDeck.SlideBackground := Format(SolidBackgroundFormat, ['ABCDEF']);
  FDeck.LayoutBackground := Format(SolidBackgroundFormat, ['112233']);

  Assert.AreEqual('ABCDEF', ReadSlide.Background.Color);
end;

procedure TPowerPointInheritanceTests.ShapeStyle_FillAndFontReferences_ResolveThroughTheme;
begin
  FDeck.SlideShapes := '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Vlak"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
                       '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="ellipse"/></p:spPr>' +
                       '<p:style><a:lnRef idx="2"><a:schemeClr val="accent2"/></a:lnRef>' +
                       '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>' +
                       '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>' +
                       '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>' +
                       '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:t>Vlak</a:t></a:r></a:p></p:txBody></p:sp>';

  const Shape = ShapeNamed(ReadSlide, 'Vlak');
  const ShapeFormat = Shape.Format;

  Assert.AreEqual('ellipse', ShapeFormat.Geometry);
  Assert.AreEqual(Ord(TPowerPointFillKind.Solid), Ord(ShapeFormat.Fill.Kind));
  Assert.AreEqual(ColorAccent1, ShapeFormat.Fill.Color);
  Assert.IsTrue(ShapeFormat.Line.Visible);
  Assert.AreEqual(ColorAccent2, ShapeFormat.Line.Color);
  Assert.AreEqual<Int64>(25400, ShapeFormat.Line.Width);
  Assert.AreEqual(ColorWhite, Shape.Paragraphs[0].Runs[0].Style.Color, 'fontRef gives lt1');
  Assert.AreEqual('Minor Font', Shape.Paragraphs[0].Runs[0].Style.FontName);
end;

procedure TPowerPointInheritanceTests.ShapeFormat_RotationAnchorAndInsets_AreRead;
begin
  FDeck.SlideShapes := Format(SlideTitleFormat, ['title']).Replace('<p:spPr/>',
    '<p:spPr><a:xfrm rot="900000" flipH="1"><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr>');

  const ShapeFormat = ShapeNamed(ReadSlide, 'Title').Format;

  Assert.AreEqual(Double(15), ShapeFormat.Rotation, 0.001);
  Assert.IsTrue(ShapeFormat.FlipHorizontal);
  Assert.AreEqual(Ord(TPowerPointTextAnchor.Bottom), Ord(ShapeFormat.Anchor), 'From the master title');
  Assert.AreEqual<Int64>(0, ShapeFormat.InsetLeft, 'From the master title');
  Assert.AreEqual<Int64>(45720, ShapeFormat.InsetTop, 'The default inset');
end;

procedure TPowerPointInheritanceTests.MasterGraphics_ShowBehindSlide_WithoutPlaceholders;
begin
  FDeck.MasterShapes := MasterTitleXml + MasterLogoXml + MasterBodyXml;
  FDeck.SlideShapes := Format(SlideTitleFormat, ['title']);

  const Slide = ReadSlide;

  Assert.AreEqual(1, Slide.InheritedShapeCount);
  Assert.AreEqual('Logo', Slide.InheritedShapes[0].Name);
  Assert.AreEqual(ColorAccent1, Slide.InheritedShapes[0].Format.Fill.Color);
  Assert.AreEqual(1, Slide.ShapeCount);
end;

procedure TPowerPointInheritanceTests.MasterGraphics_SlideHidesThem_AreNotInherited;
begin
  FDeck.MasterShapes := MasterTitleXml + MasterLogoXml;
  FDeck.SlideAttributes := ' showMasterSp="0"';

  Assert.AreEqual(0, ReadSlide.InheritedShapeCount);
end;

procedure TPowerPointInheritanceTests.HiddenShape_IsLeftOut;
begin
  FDeck.SlideShapes := '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Verborgen" hidden="1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
                       '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:sp>' +
                       Format(SlideTitleFormat, ['title']);

  const Slide = ReadSlide;

  Assert.AreEqual(1, Slide.ShapeCount);
  Assert.AreEqual('Title', Slide.Shapes[0].Name);
end;

procedure TPowerPointInheritanceTests.Table_Style_GivesHeaderFillBoldTextAndSideBorders;
begin
  FDeck.TableStyles :=
    '<a:tblStyle styleId="{TEST}" styleName="Test">' +
    '<a:wholeTbl><a:tcTxStyle><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr>' +
    '<a:insideH><a:ln w="12700"><a:solidFill><a:srgbClr val="AAAAAA"/></a:solidFill></a:ln></a:insideH></a:tcBdr>' +
    '<a:fill><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl>' +
    '<a:firstRow><a:tcTxStyle b="on"><a:schemeClr val="lt1"/></a:tcTxStyle><a:tcStyle><a:tcBdr>' +
    '<a:bottom><a:ln w="38100"><a:solidFill><a:srgbClr val="BBBBBB"/></a:solidFill></a:ln></a:bottom></a:tcBdr>' +
    '<a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:firstRow>' +
    '</a:tblStyle>';
  FDeck.SlideShapes :=
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Tabel"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="0" y="0"/><a:ext cx="200" cy="200"/></p:xfrm><a:graphic>' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>' +
    '<a:tblPr firstRow="1"><a:tableStyleId>{TEST}</a:tableStyleId></a:tblPr>' +
    '<a:tblGrid><a:gridCol w="100"/><a:gridCol w="100"/></a:tblGrid>' +
    '<a:tr h="50"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Kop</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
    '<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Kop 2</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr>' +
    '<a:tr h="60"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Waarde</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
    '<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Eigen</a:t></a:r></a:p></a:txBody>' +
    '<a:tcPr anchor="ctr"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:tcPr></a:tc></a:tr>' +
    '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';

  const Table = ShapeNamed(ReadSlide, 'Tabel').Table;
  const Header = Table.Cells[0, 0];
  const Body = Table.Cells[1, 0];
  const OwnFill = Table.Cells[1, 1];

  Assert.AreEqual<Int64>(100, Table.ColumnWidths[1]);
  Assert.AreEqual<Int64>(60, Table.RowHeights[1]);
  Assert.AreEqual(ColorAccent1, Header.Fill.Color);
  Assert.IsTrue(Header.Paragraphs[0].Runs[0].Style.Bold);
  Assert.AreEqual(ColorWhite, Header.Paragraphs[0].Runs[0].Style.Color);
  Assert.AreEqual('BBBBBB', Header.Borders[TPowerPointBorderSide.Bottom].Color, 'The first row draws its bottom edge');
  Assert.AreEqual('EEEEEE', Body.Fill.Color);
  Assert.IsFalse(Body.Paragraphs[0].Runs[0].Style.Bold);
  Assert.AreEqual(ColorBlack, Body.Paragraphs[0].Runs[0].Style.Color);
  Assert.AreEqual('AAAAAA', Body.Borders[TPowerPointBorderSide.Top].Color, 'Between rows of the whole table');
  Assert.IsFalse(Body.Borders[TPowerPointBorderSide.Bottom].Visible, 'The table style draws no outer bottom edge');
  Assert.AreEqual('FF0000', OwnFill.Fill.Color, 'A cell fill wins over the style');
  Assert.AreEqual(Ord(TPowerPointTextAnchor.Middle), Ord(OwnFill.Anchor));
end;

procedure TPowerPointInheritanceTests.Gradient_StopsWithAlpha_AreSortedWithOpacity;
begin
  FDeck.SlideShapes := '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Gloed"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
                       '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm>' +
                       '<a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:gs>' +
                       '<a:gs pos="0"><a:srgbClr val="FF0000"><a:alpha val="7000"/></a:srgbClr></a:gs></a:gsLst>' +
                       '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>' +
                       '</p:spPr></p:sp>';

  const Fill = ShapeNamed(ReadSlide, 'Gloed').Format.Fill;

  Assert.AreEqual(Ord(TPowerPointFillKind.Gradient), Ord(Fill.Kind));
  Assert.IsTrue(Fill.IsRadial);
  Assert.AreEqual(Double(0), Fill.Stops[0].Position, 0.001);
  Assert.AreEqual(0.07, Fill.Stops[0].Opacity, 0.001);
  Assert.AreEqual(Double(0), Fill.Stops[1].Opacity, 0.001);
  Assert.AreEqual(0.5, Fill.FocusX, 0.001);
end;

end.
