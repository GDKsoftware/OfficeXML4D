unit Office4D.PowerPoint.SlideHtml;

interface

uses
  System.SysUtils,
  System.Generics.Collections,
  Office4D.PowerPoint;

type
  /// <summary>
  /// Something on a slide the HTML does not show as PowerPoint does: a chart,
  /// a SmartArt diagram, another object or a picture in a format browsers do
  /// not show, each drawn as a placeholder box. Detail is English.
  /// </summary>
  TPowerPointSlideHtmlWarning = record
  public
    Kind: TPowerPointShapeKind;
    ShapeName: string;
    Detail: string;

    class function Create(const Kind: TPowerPointShapeKind; const ShapeName, Detail: string): TPowerPointSlideHtmlWarning; static;
  end;

  /// <summary>
  /// Renders one slide as a self-contained HTML document of 1920 x 1080
  /// pixels, for a browser or a headless renderer to turn into an image.
  ///
  /// The slide is scaled to fit and centred; a 4:3 slide gets bars left and
  /// right. The page shows the slide's background, the master and layout
  /// graphics, and every shape at its own or inherited position: text with
  /// its resolved size, colour, font, alignment, spacing and bullets, shapes
  /// with their fill, outline, rotation and basic geometry, lines and
  /// connectors, pictures (cropped) as data URIs, and tables as HTML tables.
  /// Charts, SmartArt and other objects become placeholder boxes and are
  /// reported as warnings.
  /// </summary>
  TPowerPointSlideHtml = class
  private
    FSlideSize: TPowerPointSlideSize;
    FScale: Double;
    FBuilder: TStringBuilder;
    FWarnings: TList<TPowerPointSlideHtmlWarning>;
    FNumbers: TArray<Integer>;
    FNumberSchemes: TArray<string>;
    FFilterCount: Integer;

    constructor Create(const SlideSize: TPowerPointSlideSize);

    function RenderSlide(const Slide: IPowerPointSlide): string;
    procedure AppendHead;
    procedure AppendBackground(const Background: TPowerPointFill);
    procedure AppendPictureLayer(const Fill: TPowerPointFill; const ClassName: string);
    procedure AppendShape(const Shape: IPowerPointShape);
    procedure AppendShapeOpen(const Shape: IPowerPointShape; const KindName, ClassName, ExtraStyle: string);
    procedure AppendTextShape(const Shape: IPowerPointShape);
    procedure AppendTextBody(const Shape: IPowerPointShape);
    procedure ResetNumbering;
    procedure AppendParagraphs(const Paragraphs: TArray<IPowerPointParagraph>; const FontScale, LineSpacingReduction: Double);
    procedure AppendParagraph(const Paragraph: IPowerPointParagraph; const IsFirst: Boolean;
                              const FontScale, LineSpacingReduction: Double);
    procedure AppendBullet(const Paragraph: IPowerPointParagraph; const FontScale: Double);
    function NextNumber(const Paragraph: IPowerPointParagraph): string;
    procedure AppendRun(const Run: IPowerPointRun; const Base: TPowerPointTextStyle; const FontScale: Double);
    procedure AppendPictureShape(const Shape: IPowerPointShape);
    procedure AppendTableShape(const Shape: IPowerPointShape);
    procedure AppendTableCell(const Cell: IPowerPointTableCell);
    procedure AppendLineShape(const Shape: IPowerPointShape);
    procedure AppendPlaceholder(const Shape: IPowerPointShape; const KindName, Detail: string);
    function ShapeStyle(const Shape: IPowerPointShape): string;
    function TransformStyle(const ShapeFormat: TPowerPointShapeFormat): string;
    function LineStyle(const Line: TPowerPointLine): string;
    function ParagraphStyle(const Paragraph: IPowerPointParagraph; const IsFirst: Boolean;
                            const FontScale, LineSpacingReduction: Double): string;
    function BorderStyle(const Cell: IPowerPointTableCell): string;
    function TextStyleCss(const Style: TPowerPointTextStyle; const FontScale: Double): string;
    class function CapitalsCss(const Capitals: TPowerPointCapitals): string; static;
    function IsLineGeometry(const Shape: IPowerPointShape): Boolean;
    function Pixels(const Emu: Int64): Integer;
    function PointPixels(const Points: Double): Integer;
    function FontPixels(const Points, FontScale: Double): Integer;
  public
    class function Render(const Slide: IPowerPointSlide; const SlideSize: TPowerPointSlideSize): string; overload; static;
    class function Render(const Presentation: IPowerPointPresentation; const SlideIndex: Integer): string; overload; static;

    /// <summary>
    /// As Render, and lists what the page shows as a placeholder.
    /// </summary>
    class function Render(const Slide: IPowerPointSlide; const SlideSize: TPowerPointSlideSize;
                          out Warnings: TArray<TPowerPointSlideHtmlWarning>): string; overload; static;
    class function Render(const Presentation: IPowerPointPresentation; const SlideIndex: Integer;
                          out Warnings: TArray<TPowerPointSlideHtmlWarning>): string; overload; static;

    destructor Destroy; override;
  end;

implementation

uses
  System.Math,
  System.StrUtils,
  Office4D.PowerPoint.Css;

const
  CanvasWidth = 1920;
  CanvasHeight = 1080;
  EmuPerPoint = 12700;
  MaxLevels = 9;

  /// A line of single spacing is 1.2 times the font size.
  SingleLineHeight = 1.2;

  /// A roundRect's corners are a sixth of its shorter side (adj 16667).
  RoundRectCornerFraction = 0.16667;

  /// Table cells have a:tcPr insets of 0.1 inch left and right and 0.05
  /// inch top and bottom unless they state others.
  CellInsetHorizontal = 91440;
  CellInsetVertical = 45720;

  LineBreakHtml = '<br>';
  FallbackFonts = 'Calibri,Carlito,Arial,sans-serif';

  GeometryEllipse = 'ellipse';
  GeometryRoundRect = 'roundRect';
  GeometryLine = 'line';
  GeometryStraightConnector = 'straightConnector1';

  ClassShape = 'shape';
  ClassPicture = 'shape picture';
  ClassPlaceholder = 'shape placeholder';
  ClassBackground = 'background';
  ClassFill = 'fill';

  KindText = 'text';
  KindPicture = 'picture';
  KindTable = 'table';
  KindChart = 'chart';
  KindDiagram = 'diagram';
  KindConnector = 'connector';
  KindOther = 'other';

  BorderSideNames: array[TPowerPointBorderSide] of string = ('left', 'top', 'right', 'bottom');

  UnsupportedShapeKind = 'Unsupported shape kind: %d';
  UnsupportedAlignment = 'Unsupported text alignment: %d';
  UnsupportedAnchor = 'Unsupported text anchor: %d';
  UnsupportedBullet = 'Unsupported bullet kind: %d';
  ChartWarning = 'Chart "%s" is shown as a placeholder';
  DiagramWarning = 'SmartArt diagram "%s" is shown as a placeholder';
  ObjectWarning = 'Object "%s" is shown as a placeholder';
  PictureWarning = 'Picture "%s" in format "%s" is shown as a placeholder';

{ TPowerPointSlideHtmlWarning }

class function TPowerPointSlideHtmlWarning.Create(const Kind: TPowerPointShapeKind;
                                                  const ShapeName, Detail: string): TPowerPointSlideHtmlWarning;
begin
  Result.Kind := Kind;
  Result.ShapeName := ShapeName;
  Result.Detail := Detail;
end;

{ TPowerPointSlideHtml }

class function TPowerPointSlideHtml.Render(const Presentation: IPowerPointPresentation; const SlideIndex: Integer): string;
begin
  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  Result := Render(Presentation.Slides[SlideIndex], Presentation.SlideSize, Warnings);
end;

class function TPowerPointSlideHtml.Render(const Slide: IPowerPointSlide; const SlideSize: TPowerPointSlideSize): string;
begin
  var Warnings: TArray<TPowerPointSlideHtmlWarning>;
  Result := Render(Slide, SlideSize, Warnings);
end;

class function TPowerPointSlideHtml.Render(const Presentation: IPowerPointPresentation; const SlideIndex: Integer;
                                           out Warnings: TArray<TPowerPointSlideHtmlWarning>): string;
begin
  Result := Render(Presentation.Slides[SlideIndex], Presentation.SlideSize, Warnings);
end;

class function TPowerPointSlideHtml.Render(const Slide: IPowerPointSlide; const SlideSize: TPowerPointSlideSize;
                                           out Warnings: TArray<TPowerPointSlideHtmlWarning>): string;
begin
  const Renderer = TPowerPointSlideHtml.Create(SlideSize);
  try
    Result := Renderer.RenderSlide(Slide);
    Warnings := Renderer.FWarnings.ToArray;
  finally
    Renderer.Free;
  end;
end;

constructor TPowerPointSlideHtml.Create(const SlideSize: TPowerPointSlideSize);
begin
  inherited Create;
  FSlideSize := SlideSize;
  FScale := Min(CanvasWidth / SlideSize.Width, CanvasHeight / SlideSize.Height);
  FBuilder := TStringBuilder.Create;
  FWarnings := TList<TPowerPointSlideHtmlWarning>.Create;
  SetLength(FNumbers, MaxLevels);
  SetLength(FNumberSchemes, MaxLevels);
end;

destructor TPowerPointSlideHtml.Destroy;
begin
  FWarnings.Free;
  FBuilder.Free;
  inherited;
end;

function TPowerPointSlideHtml.RenderSlide(const Slide: IPowerPointSlide): string;
begin
  AppendHead;

  const ContentWidth = Pixels(FSlideSize.Width);
  const ContentHeight = Pixels(FSlideSize.Height);
  const ContentLeft = (CanvasWidth - ContentWidth) div 2;
  const ContentTop = (CanvasHeight - ContentHeight) div 2;
  const Background = Slide.Background;
  var BackgroundStyle := TPowerPointCss.Background(Background);
  if not BackgroundStyle.IsEmpty then
    BackgroundStyle := Format(';background:%s', [BackgroundStyle]);

  FBuilder.AppendFormat('<div class="slide"><div class="content" style="left:%dpx;top:%dpx;width:%dpx;height:%dpx%s">',
                        [ContentLeft, ContentTop, ContentWidth, ContentHeight, BackgroundStyle]);
  AppendBackground(Background);

  for var ShapeIndex := 0 to Slide.InheritedShapeCount - 1 do
    AppendShape(Slide.InheritedShapes[ShapeIndex]);

  for var ShapeIndex := 0 to Slide.ShapeCount - 1 do
    AppendShape(Slide.Shapes[ShapeIndex]);

  FBuilder.Append('</div></div></body></html>');
  Result := FBuilder.ToString;
end;

procedure TPowerPointSlideHtml.AppendHead;
begin
  FBuilder.Append('<!DOCTYPE html><html><head><meta charset="utf-8"><title>Slide</title><style>');
  FBuilder.AppendFormat('html,body{margin:0;padding:0;width:%dpx;height:%dpx;background:#000;overflow:hidden}',
                        [CanvasWidth, CanvasHeight]);
  FBuilder.AppendFormat('.slide{position:relative;width:%dpx;height:%dpx;overflow:hidden;background:#000}',
                        [CanvasWidth, CanvasHeight]);
  FBuilder.Append('.content{position:absolute;overflow:hidden;background:#fff}');
  FBuilder.Append('.background,.fill{position:absolute;left:0;top:0;width:100%;height:100%;background-size:100% 100%}');
  FBuilder.Append('.shape{position:absolute;box-sizing:border-box}');
  FBuilder.Append('.picture{overflow:hidden}');
  FBuilder.Append('.text{position:absolute;left:0;top:0;right:0;bottom:0;box-sizing:border-box;display:flex;flex-direction:column}');
  FBuilder.AppendFormat('.shape p{margin:0;font-family:%s;line-height:%s;color:#000;white-space:pre-wrap;overflow-wrap:break-word}',
                        [FallbackFonts, TPowerPointCss.Number(SingleLineHeight)]);
  FBuilder.Append('.bullet{display:inline-block;text-indent:0;white-space:pre}');
  FBuilder.Append('.shape img{display:block;position:absolute}');
  FBuilder.AppendFormat('.shape table{border-collapse:collapse;width:100%%;height:100%%;table-layout:fixed;font-family:%s}',
                        [FallbackFonts]);
  FBuilder.Append('.shape td{box-sizing:border-box;overflow:hidden}');
  FBuilder.Append('.shape svg{position:absolute;left:0;top:0;overflow:visible}');
  FBuilder.AppendFormat('.placeholder{border:3px dashed rgba(128,128,128,0.9);background:rgba(128,128,128,0.35);display:flex;' +
                        'align-items:center;justify-content:center;font:28px %s;color:#fff;text-shadow:0 1px 3px #000}', [FallbackFonts]);
  FBuilder.Append('</style></head><body>');
end;

procedure TPowerPointSlideHtml.AppendBackground(const Background: TPowerPointFill);
begin
  if Background.Kind = TPowerPointFillKind.Picture then
    AppendPictureLayer(Background, ClassBackground);
end;

// A picture fill becomes a layer of its own, so a duotone filter recolours
// the picture and nothing on top of it.
procedure TPowerPointSlideHtml.AppendPictureLayer(const Fill: TPowerPointFill; const ClassName: string);
begin
  const Uri = TPowerPointCss.DataUri(Fill.Picture);
  if Uri.IsEmpty then
    Exit;

  var FilterStyle := '';
  const Matrix = TPowerPointCss.DuotoneMatrix(Fill.DuotoneDark, Fill.DuotoneLight);
  if not Matrix.IsEmpty then
  begin
    Inc(FFilterCount);
    FBuilder.AppendFormat('<svg width="0" height="0" style="position:absolute"><filter id="duotone%d" ' +
                          'color-interpolation-filters="sRGB"><feColorMatrix type="matrix" values="%s"/></filter></svg>',
                          [FFilterCount, Matrix]);
    FilterStyle := Format(';filter:url(#duotone%d)', [FFilterCount]);
  end;

  FBuilder.AppendFormat('<div class="%s" style="background-image:url(''%s'')%s"></div>', [ClassName, Uri, FilterStyle]);
end;

procedure TPowerPointSlideHtml.AppendShape(const Shape: IPowerPointShape);
begin
  if not Shape.HasBounds then
    Exit;

  case Shape.Kind of
    TPowerPointShapeKind.Text:
    begin
      if IsLineGeometry(Shape) then
        AppendLineShape(Shape)
      else
        AppendTextShape(Shape);
    end;
    TPowerPointShapeKind.Picture   : AppendPictureShape(Shape);
    TPowerPointShapeKind.Table     : AppendTableShape(Shape);
    TPowerPointShapeKind.Connector : AppendLineShape(Shape);
    TPowerPointShapeKind.Chart     : AppendPlaceholder(Shape, KindChart, Format(ChartWarning, [Shape.Name]));
    TPowerPointShapeKind.Diagram   : AppendPlaceholder(Shape, KindDiagram, Format(DiagramWarning, [Shape.Name]));
    TPowerPointShapeKind.Other     : AppendPlaceholder(Shape, KindOther, Format(ObjectWarning, [Shape.Name]));
  else
    raise ENotSupportedException.CreateFmt(UnsupportedShapeKind, [Ord(Shape.Kind)]);
  end;
end;

procedure TPowerPointSlideHtml.AppendShapeOpen(const Shape: IPowerPointShape; const KindName, ClassName, ExtraStyle: string);
begin
  const Bounds = Shape.Bounds;
  FBuilder.AppendFormat('<div class="%s" data-kind="%s" data-name="%s" style="left:%dpx;top:%dpx;width:%dpx;height:%dpx%s">',
                        [ClassName, KindName, TPowerPointCss.HtmlText(Shape.Name),
                         Pixels(Bounds.X), Pixels(Bounds.Y), Pixels(Bounds.Width), Pixels(Bounds.Height), ExtraStyle]);
end;

procedure TPowerPointSlideHtml.AppendTextShape(const Shape: IPowerPointShape);
begin
  AppendShapeOpen(Shape, KindText, ClassShape, ShapeStyle(Shape));
  if Shape.Format.Fill.Kind = TPowerPointFillKind.Picture then
    AppendPictureLayer(Shape.Format.Fill, ClassFill);
  AppendTextBody(Shape);
  FBuilder.Append('</div>');
end;

procedure TPowerPointSlideHtml.AppendTextBody(const Shape: IPowerPointShape);
begin
  if Shape.ParagraphCount = 0 then
    Exit;

  const ShapeFormat = Shape.Format;

  var Justify: string;
  case ShapeFormat.Anchor of
    TPowerPointTextAnchor.Top    : Justify := 'flex-start';
    TPowerPointTextAnchor.Middle : Justify := 'center';
    TPowerPointTextAnchor.Bottom : Justify := 'flex-end';
  else
    raise ENotSupportedException.CreateFmt(UnsupportedAnchor, [Ord(ShapeFormat.Anchor)]);
  end;

  var WrapStyle := '';
  if not ShapeFormat.WrapText then
    WrapStyle := ';white-space:pre';

  FBuilder.AppendFormat('<div class="text" style="padding:%dpx %dpx %dpx %dpx;justify-content:%s%s">',
                        [Pixels(ShapeFormat.InsetTop), Pixels(ShapeFormat.InsetRight),
                         Pixels(ShapeFormat.InsetBottom), Pixels(ShapeFormat.InsetLeft), Justify, WrapStyle]);

  var Paragraphs: TArray<IPowerPointParagraph>;
  SetLength(Paragraphs, Shape.ParagraphCount);
  for var ParagraphIndex := 0 to Shape.ParagraphCount - 1 do
    Paragraphs[ParagraphIndex] := Shape.Paragraphs[ParagraphIndex];
  AppendParagraphs(Paragraphs, ShapeFormat.FontScale, ShapeFormat.LineSpacingReduction);

  FBuilder.Append('</div>');
end;

procedure TPowerPointSlideHtml.AppendParagraphs(const Paragraphs: TArray<IPowerPointParagraph>;
                                                const FontScale, LineSpacingReduction: Double);
begin
  ResetNumbering;
  for var Index := 0 to High(Paragraphs) do
    AppendParagraph(Paragraphs[Index], Index = 0, FontScale, LineSpacingReduction);
end;

procedure TPowerPointSlideHtml.ResetNumbering;
begin
  for var Level := 0 to MaxLevels - 1 do
  begin
    FNumbers[Level] := 0;
    FNumberSchemes[Level] := '';
  end;
end;

procedure TPowerPointSlideHtml.AppendParagraph(const Paragraph: IPowerPointParagraph; const IsFirst: Boolean;
                                               const FontScale, LineSpacingReduction: Double);
begin
  FBuilder.AppendFormat('<p style="%s">', [ParagraphStyle(Paragraph, IsFirst, FontScale, LineSpacingReduction)]);
  AppendBullet(Paragraph, FontScale);

  const Base = Paragraph.Format.TextStyle;
  for var RunIndex := 0 to Paragraph.RunCount - 1 do
    AppendRun(Paragraph.Runs[RunIndex], Base, FontScale);

  const IsEmptyParagraph = (Paragraph.RunCount = 0);
  if IsEmptyParagraph then
    FBuilder.Append('&nbsp;');

  FBuilder.Append('</p>');
end;

// PowerPoint leaves out the space before the first paragraph of a text box.
function TPowerPointSlideHtml.ParagraphStyle(const Paragraph: IPowerPointParagraph; const IsFirst: Boolean;
                                             const FontScale, LineSpacingReduction: Double): string;
begin
  const ParagraphFormat = Paragraph.Format;

  var Alignment: string;
  case ParagraphFormat.Alignment of
    TPowerPointTextAlignment.Left    : Alignment := 'left';
    TPowerPointTextAlignment.Center  : Alignment := 'center';
    TPowerPointTextAlignment.Right   : Alignment := 'right';
    TPowerPointTextAlignment.Justify : Alignment := 'justify';
  else
    raise ENotSupportedException.CreateFmt(UnsupportedAlignment, [Ord(ParagraphFormat.Alignment)]);
  end;

  var LineHeight: string;
  const HasExactLineHeight = (ParagraphFormat.LineSpacingPoints > 0);
  if HasExactLineHeight then
    LineHeight := Format('%dpx', [FontPixels(ParagraphFormat.LineSpacingPoints, FontScale)])
  else
    LineHeight := TPowerPointCss.Number(ParagraphFormat.LineSpacing * SingleLineHeight * (1 - LineSpacingReduction));

  var SpaceBefore := FontPixels(ParagraphFormat.SpaceBefore, FontScale);
  if IsFirst then
    SpaceBefore := 0;

  const IndentLevelMargin = Pixels(ParagraphFormat.MarginLeft);
  Result := Format('text-align:%s;margin:%dpx 0 %dpx %dpx;text-indent:%dpx;line-height:%s;%s',
                   [Alignment, SpaceBefore, FontPixels(ParagraphFormat.SpaceAfter, FontScale),
                    IndentLevelMargin, Pixels(ParagraphFormat.Indent), LineHeight,
                    TextStyleCss(ParagraphFormat.TextStyle, FontScale)]);
end;

function TPowerPointSlideHtml.TextStyleCss(const Style: TPowerPointTextStyle; const FontScale: Double): string;
begin
  Result := Format('font-size:%dpx', [FontPixels(Style.FontSize, FontScale)]);

  const Color = TPowerPointCss.Color(Style.Color);
  if not Color.IsEmpty then
    Result := Result + Format(';color:%s', [Color]);
  if TPowerPointCss.IsSafeFontName(Style.FontName) then
    Result := Result + Format(';font-family:''%s'',%s', [Style.FontName, FallbackFonts]);
  if Style.Bold then
    Result := Result + ';font-weight:bold';
  if Style.Italic then
    Result := Result + ';font-style:italic';
  if Style.Underline then
    Result := Result + ';text-decoration:underline';
  Result := Result + CapitalsCss(Style.Capitals);
end;

class function TPowerPointSlideHtml.CapitalsCss(const Capitals: TPowerPointCapitals): string;
begin
  case Capitals of
    TPowerPointCapitals.None  : Result := '';
    TPowerPointCapitals.All   : Result := ';text-transform:uppercase';
    TPowerPointCapitals.Small : Result := ';font-variant:small-caps';
  else
    raise ENotSupportedException.CreateFmt('Unsupported capitals: %d', [Ord(Capitals)]);
  end;
end;

procedure TPowerPointSlideHtml.AppendBullet(const Paragraph: IPowerPointParagraph; const FontScale: Double);
begin
  const ParagraphFormat = Paragraph.Format;
  var Marker := '';

  case ParagraphFormat.BulletKind of
    TPowerPointBulletKind.None       : Marker := '';
    TPowerPointBulletKind.Character  : Marker := ParagraphFormat.BulletChar;
    TPowerPointBulletKind.AutoNumber : Marker := NextNumber(Paragraph);
  else
    raise ENotSupportedException.CreateFmt(UnsupportedBullet, [Ord(ParagraphFormat.BulletKind)]);
  end;

  const IsNumbered = (ParagraphFormat.BulletKind = TPowerPointBulletKind.AutoNumber);
  const Level = EnsureRange(Paragraph.IndentLevel, 0, MaxLevels - 1);
  if not IsNumbered then
  begin
    for var Deeper := Level to MaxLevels - 1 do
      FNumbers[Deeper] := 0;
  end;

  const HasEmptyText = (Paragraph.RunCount = 0);
  if Marker.IsEmpty or HasEmptyText then
    Exit;

  var Width := '';
  const HangingIndent = -Pixels(ParagraphFormat.Indent);
  if HangingIndent > 0 then
    Width := Format('min-width:%dpx;', [HangingIndent])
  else
    Width := 'margin-right:0.4em;';

  var Color := TPowerPointCss.Color(ParagraphFormat.BulletColor);
  if not Color.IsEmpty then
    Color := Format('color:%s;', [Color]);

  var Size := '';
  const HasOwnSize = (ParagraphFormat.BulletSize <> 1);
  if HasOwnSize then
    Size := Format('font-size:%dpx;', [FontPixels(ParagraphFormat.TextStyle.FontSize * ParagraphFormat.BulletSize, FontScale)]);

  FBuilder.AppendFormat('<span class="bullet" style="%s%s%s">%s</span>', [Width, Color, Size, TPowerPointCss.HtmlText(Marker)]);
end;

// Numbers count up through consecutive paragraphs of one level and scheme;
// a paragraph at a shallower level starts the deeper levels again.
function TPowerPointSlideHtml.NextNumber(const Paragraph: IPowerPointParagraph): string;
begin
  const ParagraphFormat = Paragraph.Format;
  const Level = EnsureRange(Paragraph.IndentLevel, 0, MaxLevels - 1);

  for var Deeper := Level + 1 to MaxLevels - 1 do
    FNumbers[Deeper] := 0;

  const ContinuesList = ((FNumbers[Level] > 0) and (FNumberSchemes[Level] = ParagraphFormat.AutoNumberScheme));
  if ContinuesList then
    FNumbers[Level] := FNumbers[Level] + 1
  else
    FNumbers[Level] := ParagraphFormat.AutoNumberStart;

  FNumberSchemes[Level] := ParagraphFormat.AutoNumberScheme;
  Result := TPowerPointCss.AutoNumber(ParagraphFormat.AutoNumberScheme, FNumbers[Level]);
end;

// A run states only how it differs from its paragraph's level style.
procedure TPowerPointSlideHtml.AppendRun(const Run: IPowerPointRun; const Base: TPowerPointTextStyle; const FontScale: Double);
begin
  const Style = Run.Style;
  var Css := '';

  if Style.Bold <> Base.Bold then
    Css := Css + IfThen(Style.Bold, 'font-weight:bold;', 'font-weight:normal;');
  if Style.Italic <> Base.Italic then
    Css := Css + IfThen(Style.Italic, 'font-style:italic;', 'font-style:normal;');
  if Style.Underline <> Base.Underline then
    Css := Css + IfThen(Style.Underline, 'text-decoration:underline;', 'text-decoration:none;');

  const RunPixels = FontPixels(Style.FontSize, FontScale);
  if RunPixels <> FontPixels(Base.FontSize, FontScale) then
    Css := Css + Format('font-size:%dpx;', [RunPixels]);

  const HasOwnColor = ((not SameText(Style.Color, Base.Color)) and TPowerPointCss.IsHexColor(Style.Color));
  if HasOwnColor then
    Css := Css + Format('color:#%s;', [Style.Color]);

  const HasOwnFont = ((Style.FontName <> Base.FontName) and TPowerPointCss.IsSafeFontName(Style.FontName));
  if HasOwnFont then
    Css := Css + Format('font-family:''%s'',sans-serif;', [Style.FontName]);

  if Style.Capitals <> Base.Capitals then
  begin
    var CapitalsRule := CapitalsCss(Style.Capitals).TrimLeft([';']);
    if CapitalsRule.IsEmpty then
      CapitalsRule := 'text-transform:none;font-variant:normal';
    Css := Css + CapitalsRule + ';';
  end;

  if Css.IsEmpty then
    FBuilder.Append('<span>')
  else
    FBuilder.AppendFormat('<span style="%s">', [Css]);

  const RunText = TPowerPointCss.HtmlText(Run.Text);
  FBuilder.Append(RunText.Replace(sLineBreak, LineBreakHtml));
  FBuilder.Append('</span>');
end;

procedure TPowerPointSlideHtml.AppendPictureShape(const Shape: IPowerPointShape);
begin
  const Uri = TPowerPointCss.DataUri(Shape.Picture);
  if Uri.IsEmpty then
  begin
    AppendPlaceholder(Shape, KindPicture, Format(PictureWarning, [Shape.Name, Shape.Picture.Extension]));
    Exit;
  end;

  AppendShapeOpen(Shape, KindPicture, ClassPicture, ShapeStyle(Shape));

  const ShapeFormat = Shape.Format;
  const VisibleWidth = Max(1 - ShapeFormat.CropLeft - ShapeFormat.CropRight, 0.01);
  const VisibleHeight = Max(1 - ShapeFormat.CropTop - ShapeFormat.CropBottom, 0.01);
  FBuilder.AppendFormat('<img alt="%s" src="%s" style="left:%s%%;top:%s%%;width:%s%%;height:%s%%">',
                        [TPowerPointCss.HtmlText(Shape.Name), Uri,
                         TPowerPointCss.Number(-ShapeFormat.CropLeft / VisibleWidth * 100),
                         TPowerPointCss.Number(-ShapeFormat.CropTop / VisibleHeight * 100),
                         TPowerPointCss.Number(100 / VisibleWidth),
                         TPowerPointCss.Number(100 / VisibleHeight)]);
  FBuilder.Append('</div>');
end;

procedure TPowerPointSlideHtml.AppendTableShape(const Shape: IPowerPointShape);
begin
  const Table = Shape.Table;
  if not Assigned(Table) then
    Exit;

  AppendShapeOpen(Shape, KindTable, ClassShape, TransformStyle(Shape.Format));
  FBuilder.Append('<table><colgroup>');
  for var Col := 0 to Table.ColCount - 1 do
    FBuilder.AppendFormat('<col style="width:%dpx">', [Pixels(Table.ColumnWidths[Col])]);
  FBuilder.Append('</colgroup>');

  for var Row := 0 to Table.RowCount - 1 do
  begin
    FBuilder.AppendFormat('<tr style="height:%dpx">', [Pixels(Table.RowHeights[Row])]);
    for var Col := 0 to Table.ColCount - 1 do
      AppendTableCell(Table.Cells[Row, Col]);
    FBuilder.Append('</tr>');
  end;

  FBuilder.Append('</table></div>');
end;

procedure TPowerPointSlideHtml.AppendTableCell(const Cell: IPowerPointTableCell);
begin
  if Cell.IsMerged then
    Exit;

  var Spans := '';
  if Cell.GridSpan > 1 then
    Spans := Spans + Format(' colspan="%d"', [Cell.GridSpan]);
  if Cell.RowSpan > 1 then
    Spans := Spans + Format(' rowspan="%d"', [Cell.RowSpan]);

  var VerticalAlign: string;
  case Cell.Anchor of
    TPowerPointTextAnchor.Top    : VerticalAlign := 'top';
    TPowerPointTextAnchor.Middle : VerticalAlign := 'middle';
    TPowerPointTextAnchor.Bottom : VerticalAlign := 'bottom';
  else
    raise ENotSupportedException.CreateFmt(UnsupportedAnchor, [Ord(Cell.Anchor)]);
  end;

  var CellStyle := Format('vertical-align:%s;padding:%dpx %dpx', [VerticalAlign, Pixels(CellInsetVertical), Pixels(CellInsetHorizontal)]);
  const Background = TPowerPointCss.Background(Cell.Fill);
  if not Background.IsEmpty then
    CellStyle := CellStyle + Format(';background:%s', [Background]);
  CellStyle := CellStyle + BorderStyle(Cell);

  FBuilder.AppendFormat('<td%s style="%s">', [Spans, CellStyle]);
  var Paragraphs: TArray<IPowerPointParagraph>;
  SetLength(Paragraphs, Cell.ParagraphCount);
  for var ParagraphIndex := 0 to Cell.ParagraphCount - 1 do
    Paragraphs[ParagraphIndex] := Cell.Paragraphs[ParagraphIndex];
  AppendParagraphs(Paragraphs, 1, 0);
  FBuilder.Append('</td>');
end;

function TPowerPointSlideHtml.BorderStyle(const Cell: IPowerPointTableCell): string;
begin
  Result := '';
  for var Side := Low(TPowerPointBorderSide) to High(TPowerPointBorderSide) do
  begin
    const Line = Cell.Borders[Side];
    const Color = TPowerPointCss.Color(Line.Color);
    const IsDrawn = (Line.Visible and not Color.IsEmpty);
    if IsDrawn then
      Result := Result + Format(';border-%s:%dpx solid %s', [BorderSideNames[Side], Max(1, Pixels(Line.Width)), Color]);
  end;
end;

// Lines and connectors are drawn from corner to corner of their box; the
// flips choose which corners.
procedure TPowerPointSlideHtml.AppendLineShape(const Shape: IPowerPointShape);
begin
  const ShapeFormat = Shape.Format;
  const Bounds = Shape.Bounds;
  const Width = Pixels(Bounds.Width);
  const Height = Pixels(Bounds.Height);

  var StartX := 0;
  var EndX := Width;
  if ShapeFormat.FlipHorizontal then
  begin
    StartX := Width;
    EndX := 0;
  end;

  var StartY := 0;
  var EndY := Height;
  if ShapeFormat.FlipVertical then
  begin
    StartY := Height;
    EndY := 0;
  end;

  AppendShapeOpen(Shape, KindConnector, ClassShape, '');
  if ShapeFormat.Line.Visible and TPowerPointCss.IsHexColor(ShapeFormat.Line.Color) then
  begin
    FBuilder.AppendFormat('<svg width="%d" height="%d"><line x1="%d" y1="%d" x2="%d" y2="%d" stroke="#%s" stroke-width="%s"/></svg>',
                          [Max(Width, 1), Max(Height, 1), StartX, StartY, EndX, EndY, ShapeFormat.Line.Color,
                           TPowerPointCss.Number(Max(ShapeFormat.Line.Width * FScale, 1))]);
  end;
  FBuilder.Append('</div>');
end;

procedure TPowerPointSlideHtml.AppendPlaceholder(const Shape: IPowerPointShape; const KindName, Detail: string);
begin
  FWarnings.Add(TPowerPointSlideHtmlWarning.Create(Shape.Kind, Shape.Name, Detail));
  AppendShapeOpen(Shape, KindName, ClassPlaceholder, TransformStyle(Shape.Format));
  FBuilder.AppendFormat('<span>%s</span></div>', [TPowerPointCss.HtmlText(Shape.Name)]);
end;

function TPowerPointSlideHtml.ShapeStyle(const Shape: IPowerPointShape): string;
begin
  const ShapeFormat = Shape.Format;
  Result := TransformStyle(ShapeFormat);

  const Background = TPowerPointCss.Background(ShapeFormat.Fill);
  if not Background.IsEmpty then
    Result := Result + Format(';background:%s', [Background]);

  Result := Result + LineStyle(ShapeFormat.Line);

  if ShapeFormat.Geometry = GeometryEllipse then
  begin
    Result := Result + ';border-radius:50%';
  end
  else if ShapeFormat.Geometry = GeometryRoundRect then
  begin
    const ShorterSide = Min(Pixels(Shape.Bounds.Width), Pixels(Shape.Bounds.Height));
    Result := Result + Format(';border-radius:%dpx', [Round(ShorterSide * RoundRectCornerFraction)]);
  end;
end;

function TPowerPointSlideHtml.TransformStyle(const ShapeFormat: TPowerPointShapeFormat): string;
begin
  var Transforms := '';
  const IsRotated = (ShapeFormat.Rotation <> 0);
  if IsRotated then
    Transforms := Transforms + Format(' rotate(%sdeg)', [TPowerPointCss.Number(ShapeFormat.Rotation)]);
  if ShapeFormat.FlipHorizontal then
    Transforms := Transforms + ' scaleX(-1)';
  if ShapeFormat.FlipVertical then
    Transforms := Transforms + ' scaleY(-1)';

  if Transforms.IsEmpty then
    Result := ''
  else
    Result := Format(';transform:%s', [Transforms.Trim]);
end;

function TPowerPointSlideHtml.LineStyle(const Line: TPowerPointLine): string;
begin
  const Color = TPowerPointCss.Color(Line.Color);
  const IsDrawn = (Line.Visible and not Color.IsEmpty);
  if not IsDrawn then
    Exit('');

  const Width = Max(1, Pixels(Line.Width));
  Result := Format(';border:%dpx solid %s', [Width, Color]);
end;

function TPowerPointSlideHtml.IsLineGeometry(const Shape: IPowerPointShape): Boolean;
begin
  const Geometry = Shape.Format.Geometry;
  Result := ((Geometry = GeometryLine) or (Geometry = GeometryStraightConnector));
end;

function TPowerPointSlideHtml.Pixels(const Emu: Int64): Integer;
begin
  Result := Round(Emu * FScale);
end;

function TPowerPointSlideHtml.PointPixels(const Points: Double): Integer;
begin
  Result := Round(Points * EmuPerPoint * FScale);
end;

function TPowerPointSlideHtml.FontPixels(const Points, FontScale: Double): Integer;
begin
  if Points <= 0 then
    Exit(0);
  Result := Max(1, Round(PointPixels(Points) * FontScale));
end;

end.
