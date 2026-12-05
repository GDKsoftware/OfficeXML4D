unit Office4D.PowerPoint;

interface

uses
  System.Classes,
  System.SysUtils,
  Office4D.Metadata;

type
  {$SCOPEDENUMS ON}
  /// <summary>
  /// What a shape on a slide holds. Other covers connectors, charts,
  /// SmartArt and any other graphic frame that is not a table.
  /// </summary>
  TPowerPointShapeKind = (Text, Picture, Table, Other);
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

    property Text: string read GetText write SetText;
    property Bold: Boolean read GetBold write SetBold;
    property Italic: Boolean read GetItalic write SetItalic;
    property Underline: Boolean read GetUnderline write SetUnderline;
    property FontName: string read GetFontName write SetFontName;
    property FontSize: Integer read GetFontSize write SetFontSize;
    property FontColor: string read GetFontColor write SetFontColor;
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

    property Text: string read GetText;
    property RunCount: Integer read GetRunCount;
    property Runs[Index: Integer]: IPowerPointRun read GetRun;
    property Bullet: Boolean read GetBullet write SetBullet;
    property IndentLevel: Integer read GetIndentLevel write SetIndentLevel;
  end;

  /// <summary>
  /// The text of a table (a:tbl in a graphic frame), one string per cell with
  /// the cell's paragraphs joined by line breaks. A merged cell's covered
  /// neighbours are empty.
  /// </summary>
  IPowerPointTable = interface
    ['{7E31A6C2-9B44-4D18-8A5F-2C6E90D1B3AB}']
    function GetRowCount: Integer;
    function GetColCount: Integer;
    function GetCellText(Row, Col: Integer): string;

    property RowCount: Integer read GetRowCount;
    property ColCount: Integer read GetColCount;
    property CellText[Row, Col: Integer]: string read GetCellText;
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
    property Bounds: TPowerPointBounds read GetBounds;
    property ParagraphCount: Integer read GetParagraphCount;
    property Paragraphs[Index: Integer]: IPowerPointParagraph read GetParagraph;
    property Text: string read GetText;
    property Picture: TPowerPointPicture read GetPicture;

    /// <summary>
    /// The table of a Table shape, nil for every other kind.
    /// </summary>
    property Table: IPowerPointTable read GetTable;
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

{ TPowerPointSection }

class function TPowerPointSection.Create(const Name: string; const FirstSlideIndex, SlideCount: Integer): TPowerPointSection;
begin
  Result.Name := Name;
  Result.FirstSlideIndex := FirstSlideIndex;
  Result.SlideCount := SlideCount;
end;

end.
