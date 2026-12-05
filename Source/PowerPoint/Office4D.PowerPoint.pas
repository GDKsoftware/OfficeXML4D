unit Office4D.PowerPoint;

interface

uses
  System.Classes,
  System.SysUtils,
  Office4D.Metadata;

type
  {$SCOPEDENUMS ON}
  /// <summary>
  /// What a shape on a slide holds. Chart and Diagram (SmartArt) are graphic
  /// frames whose content this library does not draw; Other covers any other
  /// graphic frame (OLE objects, media) and unknown shape elements.
  /// </summary>
  TPowerPointShapeKind = (Text, Picture, Table, Chart, Diagram, Connector, Other);

  TPowerPointTextAlignment = (Left, Center, Right, Justify);

  /// <summary>
  /// Where the text of a shape sits vertically (a:bodyPr anchor).
  /// </summary>
  TPowerPointTextAnchor = (Top, Middle, Bottom);

  /// <summary>
  /// The bullet of a paragraph: none, a character (a:buChar) or an automatic
  /// number (a:buAutoNum).
  /// </summary>
  TPowerPointBulletKind = (None, Character, AutoNumber);

  TPowerPointFillKind = (None, Solid, Gradient, Picture);

  /// <summary>
  /// Capitals a run is shown in (a:rPr cap): as typed, all capitals or
  /// small capitals.
  /// </summary>
  TPowerPointCapitals = (None, All, Small);

  TPowerPointBorderSide = (Left, Top, Right, Bottom);
  {$SCOPEDENUMS OFF}

  /// <summary>
  /// A position and size on the slide in EMU (914400 per inch, 12700 per
  /// point), measured from the top left corner of the slide.
  /// </summary>
  TPowerPointBounds = record
  public
    X: Int64;
    Y: Int64;
    Width: Int64;
    Height: Int64;

    class function Create(const X, Y, Width, Height: Int64): TPowerPointBounds; static;
  end;

  /// <summary>
  /// The slide size of a presentation (p:sldSz) in EMU. 16:9 is
  /// 12192000 x 6858000, 4:3 is 9144000 x 6858000.
  /// </summary>
  TPowerPointSlideSize = record
  public
    Width: Int64;
    Height: Int64;

    class function Create(const Width, Height: Int64): TPowerPointSlideSize; static;
    class function Widescreen: TPowerPointSlideSize; static;
    class function Standard: TPowerPointSlideSize; static;
  end;

  /// <summary>
  /// The image of a picture shape: the bytes of the media part and its
  /// extension in lower case without the dot (png, jpeg, emf, ...).
  /// </summary>
  TPowerPointPicture = record
  public
    Data: TBytes;
    Extension: string;

    class function Create(const Data: TBytes; const Extension: string): TPowerPointPicture; static;
  end;

  /// <summary>
  /// A section of the presentation (p14:sectionLst). FirstSlideIndex is the
  /// 0-based index of its first slide, -1 for a section without slides.
  /// </summary>
  TPowerPointSection = record
  public
    Name: string;
    FirstSlideIndex: Integer;
    SlideCount: Integer;

    class function Create(const Name: string; const FirstSlideIndex, SlideCount: Integer): TPowerPointSection; static;
  end;

  /// <summary>
  /// One colour stop of a gradient: Position from 0 to 1 along the gradient,
  /// the colour as six hex digits (RRGGBB) and its opacity from 0 to 1.
  /// </summary>
  TPowerPointGradientStop = record
  public
    Position: Double;
    Color: string;
    Opacity: Double;

    class function Create(const Position: Double; const Color: string; const Opacity: Double = 1): TPowerPointGradientStop; static;
  end;

  /// <summary>
  /// A resolved fill of a shape, a table cell or a slide background. Colours
  /// are six hex digits (RRGGBB) with theme colours, the colour map and colour
  /// transforms already applied. Opacity runs from 0 (transparent) to 1.
  /// A gradient is linear at Angle degrees (0 runs left to right, 90 top to
  /// bottom) unless IsRadial. A picture fill may carry a duotone: the picture
  /// is then drawn in shades between DuotoneDark and DuotoneLight. A radial
  /// gradient is centred at FocusX, FocusY (fractions of the box).
  /// </summary>
  TPowerPointFill = record
  public
    Kind: TPowerPointFillKind;
    Color: string;
    Opacity: Double;
    Stops: TArray<TPowerPointGradientStop>;
    Angle: Double;
    IsRadial: Boolean;
    FocusX: Double;
    FocusY: Double;
    Picture: TPowerPointPicture;
    DuotoneDark: string;
    DuotoneLight: string;

    class function None: TPowerPointFill; static;
    class function Solid(const Color: string; const Opacity: Double = 1): TPowerPointFill; static;
  end;

  /// <summary>
  /// A resolved outline: its colour (RRGGBB) and width in EMU. Visible is
  /// False for a shape without an outline.
  /// </summary>
  TPowerPointLine = record
  public
    Visible: Boolean;
    Color: string;
    Width: Int64;

    class function None: TPowerPointLine; static;
    class function Create(const Color: string; const Width: Int64): TPowerPointLine; static;
  end;

  /// <summary>
  /// The formatting a run of text is shown with, resolved through the run,
  /// the shape's list style, the layout and master placeholders, the master
  /// text styles and the theme. FontSize is in points; Color is RRGGBB;
  /// FontName is a real typeface, theme fonts (+mj-lt, +mn-lt) resolved.
  /// </summary>
  TPowerPointTextStyle = record
  public
    FontSize: Double;
    Bold: Boolean;
    Italic: Boolean;
    Underline: Boolean;
    Capitals: TPowerPointCapitals;
    Color: string;
    FontName: string;

    /// The style of text with no formatting at all: 18 point, black.
    class function Default: TPowerPointTextStyle; static;
  end;

  /// <summary>
  /// The paragraph formatting a paragraph is shown with, resolved through the
  /// same chain as TPowerPointTextStyle. MarginLeft and Indent are in EMU
  /// (Indent is negative for a hanging bullet). LineSpacing is a factor of
  /// single spacing; when LineSpacingPoints is above zero it is an exact line
  /// height instead. SpaceBefore and SpaceAfter are in points. BulletSize is
  /// the bullet's size as a factor of the text size. TextStyle is
  /// the style of the paragraph's level, which runs start from; an empty
  /// paragraph takes its height from it.
  /// </summary>
  TPowerPointParagraphFormat = record
  public
    Alignment: TPowerPointTextAlignment;
    MarginLeft: Int64;
    Indent: Int64;
    BulletKind: TPowerPointBulletKind;
    BulletChar: string;
    BulletColor: string;
    BulletSize: Double;
    AutoNumberScheme: string;
    AutoNumberStart: Integer;
    LineSpacing: Double;
    LineSpacingPoints: Double;
    SpaceBefore: Double;
    SpaceAfter: Double;
    TextStyle: TPowerPointTextStyle;

    class function Default: TPowerPointParagraphFormat; static;
  end;

  /// <summary>
  /// How a shape is drawn, resolved through the shape, its layout and master
  /// placeholders and the theme's style matrix (p:style). Geometry is the
  /// preset name (rect, ellipse, roundRect, line, ...) or 'custom'. Rotation
  /// is in degrees clockwise. The insets are in EMU. FontScale and
  /// LineSpacingReduction come from normAutofit (1 and 0 when the text fits).
  /// The crop fractions cut a picture: 0.1 removes a tenth on that side.
  /// </summary>
  TPowerPointShapeFormat = record
  public
    Fill: TPowerPointFill;
    Line: TPowerPointLine;
    Geometry: string;
    Rotation: Double;
    FlipHorizontal: Boolean;
    FlipVertical: Boolean;
    Anchor: TPowerPointTextAnchor;
    InsetLeft: Int64;
    InsetTop: Int64;
    InsetRight: Int64;
    InsetBottom: Int64;
    WrapText: Boolean;
    FontScale: Double;
    LineSpacingReduction: Double;
    CropLeft: Double;
    CropTop: Double;
    CropRight: Double;
    CropBottom: Double;

    class function Default: TPowerPointShapeFormat; static;
  end;

  IPowerPointRun = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3A7}']
    function GetText: string;
    procedure SetText(const Value: string);
    function GetBold: Boolean;
    procedure SetBold(const Value: Boolean);
    function GetItalic: Boolean;
    procedure SetItalic(const Value: Boolean);
    function GetUnderline: Boolean;
    procedure SetUnderline(const Value: Boolean);
    function GetFontName: string;
    procedure SetFontName(const Value: string);
    function GetFontSize: Integer;
    procedure SetFontSize(const Value: Integer);
    function GetFontColor: string;
    procedure SetFontColor(const Value: string);
    function GetStyle: TPowerPointTextStyle;

    property Text: string read GetText write SetText;
    property Bold: Boolean read GetBold write SetBold;
    property Italic: Boolean read GetItalic write SetItalic;
    property Underline: Boolean read GetUnderline write SetUnderline;
    property FontName: string read GetFontName write SetFontName;
    property FontSize: Integer read GetFontSize write SetFontSize;
    property FontColor: string read GetFontColor write SetFontColor;

    /// <summary>
    /// The formatting the run is shown with. The properties above hold what
    /// the run states itself; Style adds what it inherits. Setting one of
    /// them changes Style as well.
    /// </summary>
    property Style: TPowerPointTextStyle read GetStyle;
  end;

  IPowerPointParagraph = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3A8}']
    function GetText: string;
    function GetRunCount: Integer;
    function GetRun(Index: Integer): IPowerPointRun;
    function AddRun(const Text: string): IPowerPointRun;
    function GetBullet: Boolean;
    procedure SetBullet(const Value: Boolean);
    function GetIndentLevel: Integer;
    procedure SetIndentLevel(const Value: Integer);
    function GetFormat: TPowerPointParagraphFormat;

    property Text: string read GetText;
    property RunCount: Integer read GetRunCount;
    property Runs[Index: Integer]: IPowerPointRun read GetRun;

    /// <summary>
    /// True when the paragraph states a bullet or number of its own.
    /// Format.BulletKind tells whether it shows one, inherited ones included.
    /// </summary>
    property Bullet: Boolean read GetBullet write SetBullet;
    property IndentLevel: Integer read GetIndentLevel write SetIndentLevel;

    /// <summary>
    /// The paragraph formatting the paragraph is shown with, inherited
    /// formatting included.
    /// </summary>
    property Format: TPowerPointParagraphFormat read GetFormat;
  end;

  /// <summary>
  /// One cell of a table: its paragraphs and how it is drawn, the table
  /// style (first row, banded rows) already applied. GridSpan and RowSpan
  /// are 1 for a cell that is not merged; IsMerged is True for a cell that a
  /// merged neighbour covers, which is not drawn.
  /// </summary>
  IPowerPointTableCell = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3AD}']
    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IPowerPointParagraph;
    function GetText: string;
    function GetFill: TPowerPointFill;
    function GetBorder(Side: TPowerPointBorderSide): TPowerPointLine;
    function GetGridSpan: Integer;
    function GetRowSpan: Integer;
    function GetIsMerged: Boolean;
    function GetAnchor: TPowerPointTextAnchor;

    property ParagraphCount: Integer read GetParagraphCount;
    property Paragraphs[Index: Integer]: IPowerPointParagraph read GetParagraph;
    property Text: string read GetText;
    property Fill: TPowerPointFill read GetFill;
    property Borders[Side: TPowerPointBorderSide]: TPowerPointLine read GetBorder;
    property GridSpan: Integer read GetGridSpan;
    property RowSpan: Integer read GetRowSpan;
    property IsMerged: Boolean read GetIsMerged;
    property Anchor: TPowerPointTextAnchor read GetAnchor;
  end;

  /// <summary>
  /// The text of a table (a:tbl in a graphic frame), one string per cell with
  /// the cell's paragraphs joined by line breaks. A merged cell's covered
  /// neighbours are empty. Cells, ColumnWidths and RowHeights (in EMU) give
  /// what a renderer needs to draw it.
  /// </summary>
  IPowerPointTable = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3AB}']
    function GetRowCount: Integer;
    function GetColCount: Integer;
    function GetCellText(Row, Col: Integer): string;
    function GetCell(Row, Col: Integer): IPowerPointTableCell;
    function GetColumnWidth(Col: Integer): Int64;
    function GetRowHeight(Row: Integer): Int64;

    property RowCount: Integer read GetRowCount;
    property ColCount: Integer read GetColCount;
    property CellText[Row, Col: Integer]: string read GetCellText;
    property Cells[Row, Col: Integer]: IPowerPointTableCell read GetCell;
    property ColumnWidths[Col: Integer]: Int64 read GetColumnWidth;
    property RowHeights[Row: Integer]: Int64 read GetRowHeight;
  end;

  /// <summary>
  /// One shape of a slide. Shapes inside a group are listed in the group's
  /// place, with their bounds mapped through the group transform to slide
  /// coordinates; the group itself is not a shape of its own.
  /// </summary>
  IPowerPointShape = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3AC}']
    function GetId: Integer;
    function GetName: string;
    function GetKind: TPowerPointShapeKind;
    function GetPlaceholderType: string;
    function GetPlaceholderIndex: Integer;
    function GetHasGeometry: Boolean;
    function GetBounds: TPowerPointBounds;
    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IPowerPointParagraph;
    function AddParagraph: IPowerPointParagraph; overload;
    function AddParagraph(const Text: string): IPowerPointParagraph; overload;
    function GetText: string;
    function GetPicture: TPowerPointPicture;
    function GetTable: IPowerPointTable;
    function GetHasBounds: Boolean;
    function GetFormat: TPowerPointShapeFormat;

    property Id: Integer read GetId;
    property Name: string read GetName;
    property Kind: TPowerPointShapeKind read GetKind;

    /// <summary>
    /// The p:ph type (title, ctrTitle, subTitle, body, obj, pic, ...) of a
    /// placeholder, empty for a shape that is no placeholder.
    /// </summary>
    property PlaceholderType: string read GetPlaceholderType;

    /// <summary>
    /// The p:ph idx of a placeholder, -1 for a shape that is no placeholder.
    /// </summary>
    property PlaceholderIndex: Integer read GetPlaceholderIndex;

    /// <summary>
    /// True when the shape states its own position (a:xfrm or p:xfrm).
    /// A placeholder without one takes its place from the slide layout.
    /// </summary>
    property HasGeometry: Boolean read GetHasGeometry;

    /// <summary>
    /// True when the shape has a position, its own or one inherited from the
    /// matching placeholder of the slide layout or master.
    /// </summary>
    property HasBounds: Boolean read GetHasBounds;

    /// <summary>
    /// The position and size on the slide: the shape's own, or else the one
    /// it inherits (see HasBounds).
    /// </summary>
    property Bounds: TPowerPointBounds read GetBounds;
    property ParagraphCount: Integer read GetParagraphCount;
    property Paragraphs[Index: Integer]: IPowerPointParagraph read GetParagraph;
    property Text: string read GetText;
    property Picture: TPowerPointPicture read GetPicture;

    /// <summary>
    /// The table of a Table shape, nil for every other kind.
    /// </summary>
    property Table: IPowerPointTable read GetTable;

    /// <summary>
    /// How the shape is drawn: fill, outline, geometry, rotation and the
    /// layout of its text, inherited formatting included.
    /// </summary>
    property Format: TPowerPointShapeFormat read GetFormat;
  end;

  IPowerPointSlide = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3A9}']
    function GetTitle: string;
    procedure SetTitle(const Value: string);
    function GetText: string;
    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IPowerPointParagraph;
    function AddParagraph: IPowerPointParagraph; overload;
    function AddParagraph(const Text: string): IPowerPointParagraph; overload;
    function GetShapeCount: Integer;
    function GetShape(Index: Integer): IPowerPointShape;
    function GetNotes: string;
    function GetBackground: TPowerPointFill;
    function GetInheritedShapeCount: Integer;
    function GetInheritedShape(Index: Integer): IPowerPointShape;
    function AddTextBox(const Bounds: TPowerPointBounds; const Text: string): IPowerPointShape;
    function AddPicture(const Bounds: TPowerPointBounds; const Picture: TPowerPointPicture): IPowerPointShape;

    property Title: string read GetTitle write SetTitle;
    property Text: string read GetText;
    property ParagraphCount: Integer read GetParagraphCount;
    property Paragraphs[Index: Integer]: IPowerPointParagraph read GetParagraph;

    /// <summary>
    /// As read: every shape of the slide in reading order, which is the order
    /// of the shape tree (what PowerPoint's Reading Order pane shows and a
    /// screen reader follows), with grouped shapes in their group's place.
    /// Shapes added with AddTextBox and AddPicture come after them.
    /// Saving writes the title, the body and the added shapes only; shapes
    /// that were read are not written a second time.
    /// </summary>
    property ShapeCount: Integer read GetShapeCount;
    property Shapes[Index: Integer]: IPowerPointShape read GetShape;

    /// <summary>
    /// The speaker notes: the text of the notes page's body placeholder, its
    /// paragraphs joined by line breaks.
    /// </summary>
    property Notes: string read GetNotes;

    /// <summary>
    /// The background the slide is shown with: its own, or else the slide
    /// layout's, or else the slide master's. White for a slide that was not
    /// read from a file.
    /// </summary>
    property Background: TPowerPointFill read GetBackground;

    /// <summary>
    /// The shapes of the slide master and the slide layout that show on the
    /// slide behind its own shapes: logos, bars and other decoration, master
    /// shapes first. Placeholders are not among them. Empty when the layout
    /// or the slide hides the master graphics (showMasterSp="0").
    /// </summary>
    property InheritedShapeCount: Integer read GetInheritedShapeCount;
    property InheritedShapes[Index: Integer]: IPowerPointShape read GetInheritedShape;
  end;

  IPowerPointPresentation = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3AA}']
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromStream(const Stream: TStream);
    procedure SaveToFile(const FileName: string);
    procedure SaveToStream(const Stream: TStream);

    function GetText: string;
    function GetMetadata: TDocumentMetadata;

    function GetSlideCount: Integer;
    function GetSlide(Index: Integer): IPowerPointSlide;
    function AddSlide: IPowerPointSlide; overload;
    function AddSlide(const Title: string): IPowerPointSlide; overload;
    function GetSlideSize: TPowerPointSlideSize;
    procedure SetSlideSize(const Value: TPowerPointSlideSize);
    function GetSectionCount: Integer;
    function GetSection(Index: Integer): TPowerPointSection;

    property Text: string read GetText;
    property Metadata: TDocumentMetadata read GetMetadata;
    property SlideCount: Integer read GetSlideCount;
    property Slides[Index: Integer]: IPowerPointSlide read GetSlide;

    /// <summary>
    /// The slide size as read, or as the writer emits it. Widescreen (16:9)
    /// unless set otherwise.
    /// </summary>
    property SlideSize: TPowerPointSlideSize read GetSlideSize write SetSlideSize;
    property SectionCount: Integer read GetSectionCount;
    property Sections[Index: Integer]: TPowerPointSection read GetSection;
  end;

  TPowerPointPresentationFactory = class
  public
    class function CreatePresentation: IPowerPointPresentation;
  end;

implementation

uses
  Office4D.PowerPoint.Presentation;

const
  WidescreenWidth = 12192000;
  StandardWidth = 9144000;
  SlideHeight = 6858000;

  DefaultFontSize = 18;
  DefaultTextColor = '000000';
  DefaultGeometry = 'rect';

  /// a:bodyPr insets when a shape states none: 0.1 inch left and right,
  /// 0.05 inch top and bottom.
  DefaultHorizontalInset = 91440;
  DefaultVerticalInset = 45720;

class function TPowerPointPresentationFactory.CreatePresentation: IPowerPointPresentation;
begin
  Result := TPowerPointPresentation.Create;
end;

{ TPowerPointBounds }

class function TPowerPointBounds.Create(const X, Y, Width, Height: Int64): TPowerPointBounds;
begin
  Result.X := X;
  Result.Y := Y;
  Result.Width := Width;
  Result.Height := Height;
end;

{ TPowerPointSlideSize }

class function TPowerPointSlideSize.Create(const Width, Height: Int64): TPowerPointSlideSize;
begin
  Result.Width := Width;
  Result.Height := Height;
end;

class function TPowerPointSlideSize.Widescreen: TPowerPointSlideSize;
begin
  Result := TPowerPointSlideSize.Create(WidescreenWidth, SlideHeight);
end;

class function TPowerPointSlideSize.Standard: TPowerPointSlideSize;
begin
  Result := TPowerPointSlideSize.Create(StandardWidth, SlideHeight);
end;

{ TPowerPointPicture }

class function TPowerPointPicture.Create(const Data: TBytes; const Extension: string): TPowerPointPicture;
begin
  Result.Data := Data;
  Result.Extension := Extension;
end;

{ TPowerPointGradientStop }

class function TPowerPointGradientStop.Create(const Position: Double; const Color: string;
                                              const Opacity: Double): TPowerPointGradientStop;
begin
  Result.Position := Position;
  Result.Color := Color;
  Result.Opacity := Opacity;
end;

{ TPowerPointFill }

class function TPowerPointFill.None: TPowerPointFill;
begin
  Result := Default(TPowerPointFill);
  Result.Kind := TPowerPointFillKind.None;
  Result.Opacity := 1;
  Result.FocusX := 0.5;
  Result.FocusY := 0.5;
end;

class function TPowerPointFill.Solid(const Color: string; const Opacity: Double): TPowerPointFill;
begin
  Result := None;
  Result.Kind := TPowerPointFillKind.Solid;
  Result.Color := Color;
  Result.Opacity := Opacity;
end;

{ TPowerPointLine }

class function TPowerPointLine.None: TPowerPointLine;
begin
  Result.Visible := False;
  Result.Color := '';
  Result.Width := 0;
end;

class function TPowerPointLine.Create(const Color: string; const Width: Int64): TPowerPointLine;
begin
  Result.Visible := True;
  Result.Color := Color;
  Result.Width := Width;
end;

{ TPowerPointTextStyle }

class function TPowerPointTextStyle.Default: TPowerPointTextStyle;
begin
  Result.FontSize := DefaultFontSize;
  Result.Bold := False;
  Result.Italic := False;
  Result.Underline := False;
  Result.Capitals := TPowerPointCapitals.None;
  Result.Color := DefaultTextColor;
  Result.FontName := '';
end;

{ TPowerPointParagraphFormat }

class function TPowerPointParagraphFormat.Default: TPowerPointParagraphFormat;
begin
  Result.Alignment := TPowerPointTextAlignment.Left;
  Result.MarginLeft := 0;
  Result.Indent := 0;
  Result.BulletKind := TPowerPointBulletKind.None;
  Result.BulletChar := '';
  Result.BulletColor := '';
  Result.BulletSize := 1;
  Result.AutoNumberScheme := '';
  Result.AutoNumberStart := 1;
  Result.LineSpacing := 1;
  Result.LineSpacingPoints := 0;
  Result.SpaceBefore := 0;
  Result.SpaceAfter := 0;
  Result.TextStyle := TPowerPointTextStyle.Default;
end;

{ TPowerPointShapeFormat }

class function TPowerPointShapeFormat.Default: TPowerPointShapeFormat;
begin
  Result.Fill := TPowerPointFill.None;
  Result.Line := TPowerPointLine.None;
  Result.Geometry := DefaultGeometry;
  Result.Rotation := 0;
  Result.FlipHorizontal := False;
  Result.FlipVertical := False;
  Result.Anchor := TPowerPointTextAnchor.Top;
  Result.InsetLeft := DefaultHorizontalInset;
  Result.InsetTop := DefaultVerticalInset;
  Result.InsetRight := DefaultHorizontalInset;
  Result.InsetBottom := DefaultVerticalInset;
  Result.WrapText := True;
  Result.FontScale := 1;
  Result.LineSpacingReduction := 0;
  Result.CropLeft := 0;
  Result.CropTop := 0;
  Result.CropRight := 0;
  Result.CropBottom := 0;
end;

{ TPowerPointSection }

class function TPowerPointSection.Create(const Name: string; const FirstSlideIndex, SlideCount: Integer): TPowerPointSection;
begin
  Result.Name := Name;
  Result.FirstSlideIndex := FirstSlideIndex;
  Result.SlideCount := SlideCount;
end;

end.
