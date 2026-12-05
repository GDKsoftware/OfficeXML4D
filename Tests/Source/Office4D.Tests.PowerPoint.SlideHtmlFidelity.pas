unit Office4D.Tests.PowerPoint.SlideHtmlFidelity;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.PowerPoint,
  Office4D.PowerPoint.SlideHtml,
  Office4D.Tests.PackageBuilder;

type
  /// <summary>
  /// How TPowerPointSlideHtml draws what a slide inherits and states: chart
  /// and SmartArt placeholders with warnings, pictures browsers cannot show,
  /// numbered and symbol bullets, gradients with opacity, table cell borders,
  /// capitals and the first paragraph's spacing. Also the colour transforms
  /// and the XML helpers those rely on.
  /// </summary>
  [TestFixture]
  TPowerPointSlideHtmlFidelityTests = class
  private
    FFileName: string;
    FDeck: TTestDeck;

    function RenderDeck(out Warnings: TArray<TPowerPointSlideHtmlWarning>): string; overload;
    function RenderDeck: string; overload;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Chart_IsPlaceholderWithWarning;

    [Test]
    procedure SmartArt_IsPlaceholderWithWarning;

    [Test]
    procedure PictureInWindowsMetafile_IsPlaceholderWithWarning;

    [Test]
    procedure TextOnly_GivesNoWarnings;

    [Test]
    procedure AutoNumber_CountsUpPerLevel;

    [Test]
    procedure SymbolFontBullet_InPrivateUseArea_BecomesUnicode;

    [Test]
    procedure GradientWithAlpha_IsRgbaGradient;

    [Test]
    procedure TableCell_SideBordersAndFill_AreStyled;

    [Test]
    procedure Capitals_All_IsUppercaseTransform;

    [Test]
    procedure FirstParagraph_SpaceBefore_IsLeftOut;

    [Test]
    procedure Background_Gradient_IsCssGradientOnContent;

    [Test]
    procedure RotatedEllipse_IsRoundedAndRotated;

    [Test]
    procedure Connector_IsSvgLine;

    [Test]
    [TestCase('Arabic period', 'arabicPeriod,3,3.')]
    [TestCase('Arabic paren', 'arabicParenR,2,2)')]
    [TestCase('Alpha lower', 'alphaLcPeriod,3,c.')]
    [TestCase('Alpha upper both', 'alphaUcParenBoth,1,(A)')]
    [TestCase('Roman upper', 'romanUcPeriod,4,IV.')]
    [TestCase('Roman lower plain', 'romanLcPlain,9,ix')]
    [TestCase('Alpha above the schema limit', 'alphaLcPeriod,2147483647,2147483647.')]
    [TestCase('Roman above the schema limit', 'romanUcPeriod,40000,40000.')]
    procedure AutoNumberLabel_Scheme_IsFormatted(const Scheme: string; const Value: Integer; const Expected: string);

    [Test]
    [TestCase('Huge', '2147483647,32767.')]
    [TestCase('Negative', '-5,1.')]
    [TestCase('Not a number', 'abc,1.')]
    procedure AutoNumber_StartAt_IsClampedToTheSchemaRange(const StartAt, Expected: string);

    [Test]
    [TestCase('Red at half luminance', '<a:srgbClr val="FF0000"><a:lumMod val="50000"/></a:srgbClr>,800000')]
    [TestCase('Black tinted half', '<a:srgbClr val="000000"><a:tint val="50000"/></a:srgbClr>,BCBCBC')]
    [TestCase('White shaded half', '<a:srgbClr val="FFFFFF"><a:shade val="50000"/></a:srgbClr>,BCBCBC')]
    [TestCase('Preset', '<a:prstClr val="black"/>,000000')]
    [TestCase('System', '<a:sysClr val="window" lastClr="FFFFFF"/>,FFFFFF')]
    [TestCase('Luminance offset', '<a:srgbClr val="000000"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:srgbClr>,808080')]
    procedure ColorTransform_Literal_ResolvesToHex(const ColorXml, Expected: string);

    [Test]
    procedure XmlChildren_SkipNestedElementsOfTheSameName;
  end;

implementation

uses
  Office4D.Xml,
  Office4D.PowerPoint.Css,
  Office4D.PowerPoint.Colors,
  Office4D.PowerPoint.XmlChildren;

const
  GraphicFrameFormat =
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="%s"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></p:xfrm>' +
    '<a:graphic><a:graphicData uri="%s"/></a:graphic></p:graphicFrame>';
  ChartUri = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  DiagramUri = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';

  TextBoxFormat =
    '<p:sp><p:nvSpPr><p:cNvPr id="6" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>';

  StartAtParagraphFormat =
    '<a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="%s"/></a:pPr><a:r><a:t>Punt</a:t></a:r></a:p>';

  NumberedParagraphFormat =
    '<a:p><a:pPr lvl="%d" marL="457200" indent="-457200"><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:t>%s</a:t></a:r></a:p>';

{ TPowerPointSlideHtmlFidelityTests }

procedure TPowerPointSlideHtmlFidelityTests.Setup;
begin
  FFileName := TPath.Combine(TPath.GetTempPath, 'slidehtml_fidelity_' + TGUID.NewGuid.ToString + '.pptx');
  FDeck := TTestDeck.Create;
end;

procedure TPowerPointSlideHtmlFidelityTests.TearDown;
begin
  if TFile.Exists(FFileName) then
    TFile.Delete(FFileName);
end;

function TPowerPointSlideHtmlFidelityTests.RenderDeck(out Warnings: TArray<TPowerPointSlideHtmlWarning>): string;
begin
  TTestPackage.WriteDeck(FFileName, FDeck);
  const Presentation = TPowerPointPresentationFactory.CreatePresentation;
  Presentation.LoadFromFile(FFileName);
  Result := TPowerPointSlideHtml.Render(Presentation, 0, Warnings);
end;

function TPowerPointSlideHtmlFidelityTests.RenderDeck: string;
begin
  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  Result := RenderDeck(Warnings);
end;

procedure TPowerPointSlideHtmlFidelityTests.Chart_IsPlaceholderWithWarning;
begin
  FDeck.SlideShapes := Format(GraphicFrameFormat, ['Omzet', ChartUri]);

  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  const Html = RenderDeck(Warnings);

  Assert.AreEqual<Integer>(1, Length(Warnings));
  Assert.AreEqual(Ord(TPowerPointShapeKind.Chart), Ord(Warnings[0].Kind));
  Assert.AreEqual('Omzet', Warnings[0].ShapeName);
  Assert.AreEqual('Chart "Omzet" is shown as a placeholder', Warnings[0].Detail);
  Assert.Contains(Html, 'class="shape placeholder" data-kind="chart" data-name="Omzet" style="left:144px;top:144px;width:144px;height:144px');
end;

procedure TPowerPointSlideHtmlFidelityTests.SmartArt_IsPlaceholderWithWarning;
begin
  FDeck.SlideShapes := Format(GraphicFrameFormat, ['Proces', DiagramUri]);

  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  const Html = RenderDeck(Warnings);

  Assert.AreEqual<Integer>(1, Length(Warnings));
  Assert.AreEqual(Ord(TPowerPointShapeKind.Diagram), Ord(Warnings[0].Kind));
  Assert.Contains(Html, 'data-kind="diagram" data-name="Proces"');
end;

procedure TPowerPointSlideHtmlFidelityTests.PictureInWindowsMetafile_IsPlaceholderWithWarning;
begin
  const Slide = TPowerPointPresentationFactory.CreatePresentation.AddSlide;
  Slide.AddPicture(TPowerPointBounds.Create(0, 0, 914400, 914400), TPowerPointPicture.Create(TBytes.Create(1, 2, 3), 'emf'));

  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  const Html = TPowerPointSlideHtml.Render(Slide, TPowerPointSlideSize.Widescreen, Warnings);

  Assert.AreEqual<Integer>(1, Length(Warnings));
  Assert.AreEqual(Ord(TPowerPointShapeKind.Picture), Ord(Warnings[0].Kind));
  Assert.Contains(Warnings[0].Detail, '"emf"');
  Assert.Contains(Html, 'class="shape placeholder" data-kind="picture"');
end;

procedure TPowerPointSlideHtmlFidelityTests.TextOnly_GivesNoWarnings;
begin
  FDeck.SlideShapes := Format(TextBoxFormat, ['<a:p><a:r><a:t>Alleen tekst</a:t></a:r></a:p>']);

  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  const Html = RenderDeck(Warnings);

  Assert.AreEqual<Integer>(0, Length(Warnings));
  Assert.Contains(Html, 'Alleen tekst');
end;

procedure TPowerPointSlideHtmlFidelityTests.AutoNumber_CountsUpPerLevel;
begin
  FDeck.SlideShapes := Format(TextBoxFormat, [Format(NumberedParagraphFormat, [0, 'Een']) +
                                              Format(NumberedParagraphFormat, [0, 'Twee']) +
                                              Format(NumberedParagraphFormat, [1, 'Twee a']) +
                                              Format(NumberedParagraphFormat, [1, 'Twee b']) +
                                              Format(NumberedParagraphFormat, [0, 'Drie'])]);

  const Html = RenderDeck;

  Assert.Contains(Html, '>1.</span><span>Een');
  Assert.Contains(Html, '>2.</span><span>Twee</span>');
  Assert.Contains(Html, '>1.</span><span>Twee a');
  Assert.Contains(Html, '>2.</span><span>Twee b');
  Assert.Contains(Html, '>3.</span><span>Drie');
  Assert.Contains(Html, 'min-width:72px', 'A hanging indent of half an inch');
end;

procedure TPowerPointSlideHtmlFidelityTests.SymbolFontBullet_InPrivateUseArea_BecomesUnicode;
begin
  FDeck.SlideShapes := Format(TextBoxFormat, ['<a:p><a:pPr><a:buFont typeface="Wingdings 3"/><a:buChar char="' + #$F075 + '"/>' +
                                              '</a:pPr><a:r><a:t>Punt</a:t></a:r></a:p>']);

  const Html = RenderDeck;

  Assert.Contains(Html, #$25B6 + '</span><span>Punt');
end;

procedure TPowerPointSlideHtmlFidelityTests.GradientWithAlpha_IsRgbaGradient;
begin
  FDeck.SlideShapes := '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Gloed"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
                       '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
                       '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:gs>' +
                       '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>' +
                       '</p:spPr></p:sp>';

  const Html = RenderDeck;

  Assert.Contains(Html, 'background:linear-gradient(90deg,rgba(255,0,0,0.5) 0%,#0000FF 100%)');
end;

procedure TPowerPointSlideHtmlFidelityTests.TableCell_SideBordersAndFill_AreStyled;
begin
  FDeck.SlideShapes :=
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Tabel"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm><a:graphic>' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
    '<a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="457200"><a:tc><a:txBody><a:bodyPr/>' +
    '<a:p><a:r><a:t>Cel</a:t></a:r></a:p></a:txBody><a:tcPr>' +
    '<a:lnB w="25400"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:lnB>' +
    '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>';

  const Html = RenderDeck;

  Assert.Contains(Html, '<col style="width:144px">');
  Assert.Contains(Html, '<tr style="height:72px">');
  Assert.Contains(Html, 'background:#FFFF00;border-bottom:4px solid #00FF00">');
  Assert.DoesNotContain(Html, 'border-top:');
end;

procedure TPowerPointSlideHtmlFidelityTests.Capitals_All_IsUppercaseTransform;
begin
  FDeck.SlideShapes := Format(TextBoxFormat, ['<a:p><a:r><a:rPr cap="all"/><a:t>klein</a:t></a:r></a:p>']);

  const Html = RenderDeck;

  Assert.Contains(Html, '<span style="text-transform:uppercase;">klein</span>');
end;

procedure TPowerPointSlideHtmlFidelityTests.FirstParagraph_SpaceBefore_IsLeftOut;
begin
  const SpacedParagraph = '<a:p><a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr><a:r><a:t>%s</a:t></a:r></a:p>';
  FDeck.SlideShapes := Format(TextBoxFormat, [Format(SpacedParagraph, ['Eerste']) + Format(SpacedParagraph, ['Tweede'])]);

  const Html = RenderDeck;

  Assert.Contains(Html, 'margin:0px 0 0px 0px;');
  Assert.Contains(Html, 'margin:20px 0 0px 0px;', 'Ten points is 20 pixels at 1920 wide');
end;

procedure TPowerPointSlideHtmlFidelityTests.Background_Gradient_IsCssGradientOnContent;
begin
  FDeck.MasterBackground := '<p:bg><p:bgRef idx="1002"><a:srgbClr val="FF0000"/></p:bgRef></p:bg>';

  const Html = RenderDeck;

  Assert.Contains(Html, 'height:1080px;background:linear-gradient(180deg,#FF0000 0%,');
end;

procedure TPowerPointSlideHtmlFidelityTests.RotatedEllipse_IsRoundedAndRotated;
begin
  FDeck.SlideShapes := '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Ovaal"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
                       '<p:spPr><a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
                       '<a:prstGeom prst="ellipse"/><a:solidFill><a:srgbClr val="123456"/></a:solidFill>' +
                       '<a:ln w="12700"><a:solidFill><a:srgbClr val="654321"/></a:solidFill></a:ln></p:spPr></p:sp>';

  const Html = RenderDeck;

  Assert.Contains(Html, 'width:144px;height:72px;transform:rotate(90deg);background:#123456;border:2px solid #654321;border-radius:50%');
end;

procedure TPowerPointSlideHtmlFidelityTests.Connector_IsSvgLine;
begin
  FDeck.SlideShapes := '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="Lijn"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>' +
                       '<p:spPr><a:xfrm flipV="1"><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
                       '<a:prstGeom prst="line"/><a:ln w="25400"><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></a:ln>' +
                       '</p:spPr></p:cxnSp>';

  const Html = RenderDeck;

  Assert.Contains(Html, 'data-kind="connector" data-name="Lijn"');
  Assert.Contains(Html, '<line x1="0" y1="72" x2="144" y2="0" stroke="#00AA00" stroke-width="4"/>');
end;

procedure TPowerPointSlideHtmlFidelityTests.AutoNumberLabel_Scheme_IsFormatted(const Scheme: string; const Value: Integer;
                                                                                 const Expected: string);
begin
  Assert.AreEqual(Expected, TPowerPointCss.AutoNumber(Scheme, Value));
end;

procedure TPowerPointSlideHtmlFidelityTests.AutoNumber_StartAt_IsClampedToTheSchemaRange(const StartAt, Expected: string);
begin
  FDeck.SlideShapes := Format(TextBoxFormat, [Format(StartAtParagraphFormat, [StartAt]) +
                                              Format(StartAtParagraphFormat, [StartAt])]);

  const Html = RenderDeck;

  Assert.Contains(Html, Format('>%s</span><span>Punt', [Expected]));
end;

procedure TPowerPointSlideHtmlFidelityTests.ColorTransform_Literal_ResolvesToHex(const ColorXml, Expected: string);
begin
  const Resolver = TPowerPointColorResolver.Create(nil);
  try
    var Color: string;
    Assert.IsTrue(Resolver.TryResolve(ColorXml, Color));
    Assert.AreEqual(Expected, Color);
  finally
    Resolver.Free;
  end;
end;

procedure TPowerPointSlideHtmlFidelityTests.XmlChildren_SkipNestedElementsOfTheSameName;
begin
  const Xml = '<a:solidFill><a:srgbClr val="111111"/></a:solidFill><!-- note -->' +
              '<a:ln w="1"><a:solidFill><a:srgbClr val="222222"/></a:solidFill></a:ln><a:prstGeom prst="rect"/>';

  const Children = TXmlChildren.All(Xml);
  const Fills = TXmlChildren.Named(Xml, 'a:solidFill');

  Assert.AreEqual<Integer>(3, Length(Children));
  Assert.AreEqual('a:prstGeom', TXmlChildren.NameOf(Children[2]));
  Assert.AreEqual<Integer>(1, Length(Fills), 'The fill inside a:ln is not a child');
  Assert.Contains(Fills[0].Inner, '111111');

  var Outline: TXmlElement;
  Assert.IsTrue(TXmlChildren.TryGetPath(Xml, ['a:ln', 'a:solidFill', 'a:srgbClr'], Outline));
  Assert.AreEqual('222222', Outline.Attribute('val'));
end;

end.
