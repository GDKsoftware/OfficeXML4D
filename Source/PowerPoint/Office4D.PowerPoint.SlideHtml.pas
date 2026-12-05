unit Office4D.PowerPoint.SlideHtml;

interface

uses
  System.SysUtils,
  Office4D.PowerPoint;

type
  /// <summary>
  /// Renders one slide as a self-contained HTML document of 1920 x 1080
  /// pixels, for a browser or a headless renderer to turn into an image.
  ///
  /// The slide is scaled to fit and centred; a 4:3 slide gets bars left and
  /// right. Only shapes that state their own position (HasGeometry) are
  /// placed: text boxes with their runs, pictures as data URIs and tables as
  /// HTML tables. A placeholder that takes its position from the slide layout
  /// is left out, as are connectors, charts and other graphic frames.
  /// </summary>
  TPowerPointSlideHtml = class
  private
    FSlideSize: TPowerPointSlideSize;
    FScale: Double;
    FBuilder: TStringBuilder;

    constructor Create(const SlideSize: TPowerPointSlideSize);

    function RenderSlide(const Slide: IPowerPointSlide): string;
    procedure AppendHead;
    procedure AppendShape(const Shape: IPowerPointShape);
    procedure AppendText(const Shape: IPowerPointShape);
    procedure AppendParagraph(const Paragraph: IPowerPointParagraph);
    procedure AppendRun(const Run: IPowerPointRun);
    procedure AppendPicture(const Shape: IPowerPointShape);
    procedure AppendTable(const Table: IPowerPointTable);
    function Pixels(const Emu: Int64): Integer;
    function FontPixels(const Points: Integer): Integer;
    function DataUri(const Picture: TPowerPointPicture): string;
    class function ImageMimeType(const Extension: string; out MimeType: string): Boolean; static;
    class function HtmlText(const Value: string): string; static;
    class function IsHexColor(const Value: string): Boolean; static;
    class function IsSafeFontName(const Value: string): Boolean; static;
  public
    class function Render(const Slide: IPowerPointSlide; const SlideSize: TPowerPointSlideSize): string; overload; static;
    class function Render(const Presentation: IPowerPointPresentation; const SlideIndex: Integer): string; overload; static;

    destructor Destroy; override;
  end;

implementation

uses
  System.Character,
  System.Math,
  System.NetEncoding;

const
  CanvasWidth = 1920;
  CanvasHeight = 1080;
  EmuPerPoint = 12700;
  DefaultFontPoints = 18;
  IndentPixelsPerLevel = 40;
  BulletPrefix = '&#8226;&nbsp;';
  NoLineBreaks = 0;
  HexColorLength = 6;
  LineBreakHtml = '<br>';

  UnsupportedShapeKind = 'Unsupported shape kind: %d';

  KindText = 'text';
  KindPicture = 'picture';
  KindTable = 'table';

{ TPowerPointSlideHtml }

class function TPowerPointSlideHtml.Render(const Presentation: IPowerPointPresentation; const SlideIndex: Integer): string;
begin
  Result := Render(Presentation.Slides[SlideIndex], Presentation.SlideSize);
end;

class function TPowerPointSlideHtml.Render(const Slide: IPowerPointSlide; const SlideSize: TPowerPointSlideSize): string;
begin
  const Renderer = TPowerPointSlideHtml.Create(SlideSize);
  try
    Result := Renderer.RenderSlide(Slide);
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
end;

destructor TPowerPointSlideHtml.Destroy;
begin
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
  FBuilder.AppendFormat('<div class="slide"><div class="content" style="left:%dpx;top:%dpx;width:%dpx;height:%dpx">',
                        [ContentLeft, ContentTop, ContentWidth, ContentHeight]);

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
  FBuilder.Append('.shape{position:absolute;box-sizing:border-box;overflow:hidden}');
  FBuilder.Append('.shape p{margin:0;font-family:Calibri,Carlito,Arial,sans-serif;line-height:1.2;color:#000}');
  FBuilder.Append('.shape img{display:block;width:100%;height:100%}');
  FBuilder.Append('.shape table{border-collapse:collapse;width:100%;height:100%;font-family:Calibri,Carlito,Arial,sans-serif}');
  FBuilder.Append('.shape td{border:1px solid #808080;padding:4px 8px;vertical-align:top}');
  FBuilder.Append('</style></head><body>');
end;

procedure TPowerPointSlideHtml.AppendShape(const Shape: IPowerPointShape);
begin
  if not Shape.HasGeometry then
    Exit;

  var Kind := '';
  case Shape.Kind of
    TPowerPointShapeKind.Text    : Kind := KindText;
    TPowerPointShapeKind.Picture : Kind := KindPicture;
    TPowerPointShapeKind.Table   : Kind := KindTable;
    TPowerPointShapeKind.Other   : Exit;
  else
    raise ENotSupportedException.CreateFmt(UnsupportedShapeKind, [Ord(Shape.Kind)]);
  end;

  const Bounds = Shape.Bounds;
  FBuilder.AppendFormat('<div class="shape" data-kind="%s" data-name="%s" style="left:%dpx;top:%dpx;width:%dpx;height:%dpx">',
                        [Kind, HtmlText(Shape.Name), Pixels(Bounds.X), Pixels(Bounds.Y), Pixels(Bounds.Width), Pixels(Bounds.Height)]);

  case Shape.Kind of
    TPowerPointShapeKind.Text    : AppendText(Shape);
    TPowerPointShapeKind.Picture : AppendPicture(Shape);
    TPowerPointShapeKind.Table   : AppendTable(Shape.Table);
  else
    raise ENotSupportedException.CreateFmt(UnsupportedShapeKind, [Ord(Shape.Kind)]);
  end;

  FBuilder.Append('</div>');
end;

procedure TPowerPointSlideHtml.AppendText(const Shape: IPowerPointShape);
begin
  for var ParagraphIndex := 0 to Shape.ParagraphCount - 1 do
    AppendParagraph(Shape.Paragraphs[ParagraphIndex]);
end;

procedure TPowerPointSlideHtml.AppendParagraph(const Paragraph: IPowerPointParagraph);
begin
  var FontPoints := DefaultFontPoints;
  for var RunIndex := 0 to Paragraph.RunCount - 1 do
  begin
    const RunPoints = Paragraph.Runs[RunIndex].FontSize;
    const HasOwnSize = (RunPoints > 0);
    if HasOwnSize then
    begin
      FontPoints := RunPoints;
      Break;
    end;
  end;

  FBuilder.AppendFormat('<p style="font-size:%dpx;padding-left:%dpx">',
                        [FontPixels(FontPoints), Paragraph.IndentLevel * IndentPixelsPerLevel]);
  if Paragraph.Bullet then
    FBuilder.Append(BulletPrefix);

  for var RunIndex := 0 to Paragraph.RunCount - 1 do
    AppendRun(Paragraph.Runs[RunIndex]);

  const IsEmptyParagraph = (Paragraph.RunCount = 0);
  if IsEmptyParagraph then
    FBuilder.Append('&nbsp;');

  FBuilder.Append('</p>');
end;

procedure TPowerPointSlideHtml.AppendRun(const Run: IPowerPointRun);
begin
  var Style := '';
  if Run.Bold then
    Style := Style + 'font-weight:bold;';
  if Run.Italic then
    Style := Style + 'font-style:italic;';
  if Run.Underline then
    Style := Style + 'text-decoration:underline;';
  const HasFontSize = (Run.FontSize > 0);
  if HasFontSize then
    Style := Style + Format('font-size:%dpx;', [FontPixels(Run.FontSize)]);
  if IsHexColor(Run.FontColor) then
    Style := Style + Format('color:#%s;', [Run.FontColor]);
  if IsSafeFontName(Run.FontName) then
    Style := Style + Format('font-family:''%s'',sans-serif;', [Run.FontName]);

  if Style.IsEmpty then
    FBuilder.Append('<span>')
  else
    FBuilder.AppendFormat('<span style="%s">', [Style]);

  const RunHtml = HtmlText(Run.Text).Replace(sLineBreak, LineBreakHtml);
  FBuilder.Append(RunHtml);
  FBuilder.Append('</span>');
end;

procedure TPowerPointSlideHtml.AppendPicture(const Shape: IPowerPointShape);
begin
  const Uri = DataUri(Shape.Picture);
  if not Uri.IsEmpty then
    FBuilder.AppendFormat('<img alt="%s" src="%s">', [HtmlText(Shape.Name), Uri]);
end;

procedure TPowerPointSlideHtml.AppendTable(const Table: IPowerPointTable);
begin
  if not Assigned(Table) then
    Exit;

  FBuilder.Append('<table>');
  for var Row := 0 to Table.RowCount - 1 do
  begin
    FBuilder.Append('<tr>');
    for var Col := 0 to Table.ColCount - 1 do
    begin
      const CellHtml = HtmlText(Table.CellText[Row, Col]).Replace(sLineBreak, LineBreakHtml);
      FBuilder.AppendFormat('<td>%s</td>', [CellHtml]);
    end;
    FBuilder.Append('</tr>');
  end;
  FBuilder.Append('</table>');
end;

function TPowerPointSlideHtml.Pixels(const Emu: Int64): Integer;
begin
  Result := Round(Emu * FScale);
end;

function TPowerPointSlideHtml.FontPixels(const Points: Integer): Integer;
begin
  Result := Max(1, Pixels(Int64(Points) * EmuPerPoint));
end;

// Only formats a browser shows get a data URI; a picture in another format
// (EMF, WMF, TIFF) is left out and its frame stays empty.
function TPowerPointSlideHtml.DataUri(const Picture: TPowerPointPicture): string;
begin
  var MimeType: string;
  const CanShow = ((Length(Picture.Data) > 0) and ImageMimeType(Picture.Extension, MimeType));
  if not CanShow then
    Exit('');

  const Encoding = TBase64Encoding.Create(NoLineBreaks);
  try
    Result := Format('data:%s;base64,%s', [MimeType, Encoding.EncodeBytesToString(Picture.Data)]);
  finally
    Encoding.Free;
  end;
end;

class function TPowerPointSlideHtml.ImageMimeType(const Extension: string; out MimeType: string): Boolean;
begin
  const Lower = Extension.ToLower;
  Result := True;

  if Lower = 'png' then
    MimeType := 'image/png'
  else if (Lower = 'jpg') or (Lower = 'jpeg') then
    MimeType := 'image/jpeg'
  else if Lower = 'gif' then
    MimeType := 'image/gif'
  else if Lower = 'bmp' then
    MimeType := 'image/bmp'
  else if Lower = 'webp' then
    MimeType := 'image/webp'
  else if Lower = 'svg' then
    MimeType := 'image/svg+xml'
  else
    Result := False;
end;

class function TPowerPointSlideHtml.HtmlText(const Value: string): string;
begin
  Result := Value;
  Result := Result.Replace('&', '&amp;');
  Result := Result.Replace('<', '&lt;');
  Result := Result.Replace('>', '&gt;');
  Result := Result.Replace('"', '&quot;');
  Result := Result.Replace('''', '&#39;');
end;

class function TPowerPointSlideHtml.IsHexColor(const Value: string): Boolean;
begin
  const HasColorLength = (Value.Length = HexColorLength);
  if not HasColorLength then
    Exit(False);

  for var Character in Value do
  begin
    const IsHexDigit = CharInSet(Character, ['0'..'9', 'a'..'f', 'A'..'F']);
    if not IsHexDigit then
      Exit(False);
  end;
  Result := True;
end;

class function TPowerPointSlideHtml.IsSafeFontName(const Value: string): Boolean;
begin
  if Value.Trim.IsEmpty then
    Exit(False);

  for var Character in Value do
  begin
    const IsAllowed = (Character.IsLetterOrDigit or CharInSet(Character, [' ', '-', '_']));
    if not IsAllowed then
      Exit(False);
  end;
  Result := True;
end;

end.
