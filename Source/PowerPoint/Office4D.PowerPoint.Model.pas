unit Office4D.PowerPoint.Model;

interface

uses
  System.SysUtils,
  System.Generics.Collections,
  Office4D.PowerPoint,
  Office4D.Metadata;

type
  /// <summary>
  /// Not part of the public API: the shapes added in code with AddTextBox
  /// and AddPicture, which the writer emits after the title and the body.
  /// Shapes read from a file are not among them, so a slide that was read
  /// is written as its title and body.
  /// </summary>
  IPowerPointAddedShapes = interface
    ['{3253234F-14A9-4989-ABB5-C64A02002DA2}']
    function GetAddedShapes: TArray<IPowerPointShape>;
  end;

  TPowerPointRun = class(TInterfacedObject, IPowerPointRun)
  private
    FText: string;
    FBold: Boolean;
    FItalic: Boolean;
    FUnderline: Boolean;
    FFontName: string;
    FFontSize: Integer;
    FFontColor: string;
    FStyle: TPowerPointTextStyle;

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
  public
    constructor Create;

    /// Not part of IPowerPointRun: the reader sets the resolved style.
    procedure SetStyle(const Style: TPowerPointTextStyle);
  end;

  TPowerPointParagraph = class(TInterfacedObject, IPowerPointParagraph)
  private
    FRuns: TList<IPowerPointRun>;
    FBullet: Boolean;
    FIndentLevel: Integer;
    FFormat: TPowerPointParagraphFormat;

    function GetText: string;
    function GetRunCount: Integer;
    function GetRun(Index: Integer): IPowerPointRun;
    function GetBullet: Boolean;
    procedure SetBullet(const Value: Boolean);
    function GetIndentLevel: Integer;
    procedure SetIndentLevel(const Value: Integer);
    function GetFormat: TPowerPointParagraphFormat;
  public
    constructor Create;
    destructor Destroy; override;

    function AddRun(const Text: string): IPowerPointRun;

    /// Not part of IPowerPointParagraph: the reader sets the resolved format.
    procedure SetFormat(const Format: TPowerPointParagraphFormat);
  end;

  TPowerPointTableCell = class(TInterfacedObject, IPowerPointTableCell)
  private
    FParagraphs: TList<IPowerPointParagraph>;
    FFill: TPowerPointFill;
    FBorders: array[TPowerPointBorderSide] of TPowerPointLine;
    FGridSpan: Integer;
    FRowSpan: Integer;
    FIsMerged: Boolean;
    FAnchor: TPowerPointTextAnchor;

    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IPowerPointParagraph;
    function GetText: string;
    function GetFill: TPowerPointFill;
    function GetBorder(Side: TPowerPointBorderSide): TPowerPointLine;
    function GetGridSpan: Integer;
    function GetRowSpan: Integer;
    function GetIsMerged: Boolean;
    function GetAnchor: TPowerPointTextAnchor;
  public
    constructor Create;
    destructor Destroy; override;

    function AddParagraph: TPowerPointParagraph;
    procedure SetFill(const Fill: TPowerPointFill);
    procedure SetBorder(const Side: TPowerPointBorderSide; const Border: TPowerPointLine);
    procedure SetSpans(const GridSpan, RowSpan: Integer);
    procedure SetMerged(const IsMerged: Boolean);
    procedure SetAnchor(const Anchor: TPowerPointTextAnchor);
  end;

  TPowerPointTable = class(TInterfacedObject, IPowerPointTable)
  private
    FCells: TArray<TArray<string>>;
    FCellObjects: TArray<TArray<IPowerPointTableCell>>;
    FColumnWidths: TArray<Int64>;
    FRowHeights: TArray<Int64>;
    FColCount: Integer;

    function GetRowCount: Integer;
    function GetColCount: Integer;
    function GetCellText(Row, Col: Integer): string;
    function GetCell(Row, Col: Integer): IPowerPointTableCell;
    function GetColumnWidth(Col: Integer): Int64;
    function GetRowHeight(Row: Integer): Int64;
  public
    constructor Create(const RowCount, ColCount: Integer);

    procedure SetCellText(const Row, Col: Integer; const Text: string);
    procedure SetCell(const Row, Col: Integer; const Cell: IPowerPointTableCell);
    procedure SetColumnWidth(const Col: Integer; const Width: Int64);
    procedure SetRowHeight(const Row: Integer; const Height: Int64);
  end;

  TPowerPointShape = class(TInterfacedObject, IPowerPointShape)
  private
    FId: Integer;
    FName: string;
    FKind: TPowerPointShapeKind;
    FPlaceholderType: string;
    FPlaceholderIndex: Integer;
    FHasGeometry: Boolean;
    FBounds: TPowerPointBounds;
    FParagraphs: TList<IPowerPointParagraph>;
    FPicture: TPowerPointPicture;
    FTable: IPowerPointTable;
    FHasInheritedBounds: Boolean;
    FInheritedBounds: TPowerPointBounds;
    FFormat: TPowerPointShapeFormat;

    function GetId: Integer;
    function GetName: string;
    function GetKind: TPowerPointShapeKind;
    function GetPlaceholderType: string;
    function GetPlaceholderIndex: Integer;
    function GetHasGeometry: Boolean;
    function GetBounds: TPowerPointBounds;
    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IPowerPointParagraph;
    function GetText: string;
    function GetPicture: TPowerPointPicture;
    function GetTable: IPowerPointTable;
    function GetHasBounds: Boolean;
    function GetFormat: TPowerPointShapeFormat;
  public
    constructor Create(const Id: Integer; const Name: string; const Kind: TPowerPointShapeKind);
    destructor Destroy; override;

    function AddParagraph: IPowerPointParagraph; overload;
    function AddParagraph(const Text: string): IPowerPointParagraph; overload;
    procedure SetPlaceholder(const PlaceholderType: string; const PlaceholderIndex: Integer);
    procedure SetBounds(const Bounds: TPowerPointBounds);
    procedure SetPicture(const Picture: TPowerPointPicture);
    procedure SetTable(const Table: IPowerPointTable);
    procedure SetInheritedBounds(const Bounds: TPowerPointBounds);
    procedure SetFormat(const Format: TPowerPointShapeFormat);
  end;

  TPowerPointSlide = class(TInterfacedObject, IPowerPointSlide, IPowerPointAddedShapes)
  private
    FTitle: string;
    FParagraphs: TList<IPowerPointParagraph>;
    FShapes: TList<IPowerPointShape>;
    FAddedShapes: TList<IPowerPointShape>;
    FInheritedShapes: TList<IPowerPointShape>;
    FNotes: string;
    FBackground: TPowerPointFill;

    function GetTitle: string;
    procedure SetTitle(const Value: string);
    function GetText: string;
    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IPowerPointParagraph;
    function GetShapeCount: Integer;
    function GetShape(Index: Integer): IPowerPointShape;
    function GetNotes: string;
    function GetBackground: TPowerPointFill;
    function GetInheritedShapeCount: Integer;
    function GetInheritedShape(Index: Integer): IPowerPointShape;
    function GetAddedShapes: TArray<IPowerPointShape>;
    function NextShapeId: Integer;
    procedure AddCreatedShape(const Shape: IPowerPointShape);
  public
    constructor Create;
    destructor Destroy; override;

    function AddParagraph: IPowerPointParagraph; overload;
    function AddParagraph(const Text: string): IPowerPointParagraph; overload;
    function AddTextBox(const Bounds: TPowerPointBounds; const Text: string): IPowerPointShape;
    function AddPicture(const Bounds: TPowerPointBounds; const Picture: TPowerPointPicture): IPowerPointShape;

    /// Not part of IPowerPointSlide: what a reader fills.
    procedure AddShape(const Shape: IPowerPointShape);
    procedure AddInheritedShape(const Shape: IPowerPointShape);
    procedure SetNotes(const Value: string);
    procedure SetBackground(const Background: TPowerPointFill);
  end;

  /// <summary>
  /// Everything a presentation holds: what a reader fills and a writer emits.
  /// Keeping it in one object lets the reader and the writer work on a
  /// presentation without knowing TPowerPointPresentation, or each other.
  /// </summary>
  TPowerPointContent = class
  private
    FSlides: TList<IPowerPointSlide>;
    FMetadata: TDocumentMetadata;
    FSlideSize: TPowerPointSlideSize;
    FSections: TList<TPowerPointSection>;
  public
    constructor Create;
    destructor Destroy; override;

    procedure Clear;
    function AddSlide: IPowerPointSlide;

    property Slides: TList<IPowerPointSlide> read FSlides;
    property Metadata: TDocumentMetadata read FMetadata write FMetadata;
    property SlideSize: TPowerPointSlideSize read FSlideSize write FSlideSize;
    property Sections: TList<TPowerPointSection> read FSections;
  end;

implementation

const
  NoPlaceholder = -1;
  TextBoxNamePrefix = 'TextBox';
  PictureNamePrefix = 'Picture';
  ShapeNameFormat = '%s %d';

  /// The writer gives the title and body placeholders ids 2 and 3, so the
  /// shapes added in code start after them.
  FirstAddedShapeId = 4;

  WhiteColor = 'FFFFFF';
  SingleSpan = 1;

{ TPowerPointRun }

constructor TPowerPointRun.Create;
begin
  inherited Create;
  FStyle := TPowerPointTextStyle.Default;
end;

function TPowerPointRun.GetText: string;
begin
  Result := FText;
end;

procedure TPowerPointRun.SetText(const Value: string);
begin
  FText := Value;
end;

function TPowerPointRun.GetBold: Boolean;
begin
  Result := FBold;
end;

procedure TPowerPointRun.SetBold(const Value: Boolean);
begin
  FBold := Value;
  FStyle.Bold := Value;
end;

function TPowerPointRun.GetItalic: Boolean;
begin
  Result := FItalic;
end;

procedure TPowerPointRun.SetItalic(const Value: Boolean);
begin
  FItalic := Value;
  FStyle.Italic := Value;
end;

function TPowerPointRun.GetUnderline: Boolean;
begin
  Result := FUnderline;
end;

procedure TPowerPointRun.SetUnderline(const Value: Boolean);
begin
  FUnderline := Value;
  FStyle.Underline := Value;
end;

function TPowerPointRun.GetFontName: string;
begin
  Result := FFontName;
end;

procedure TPowerPointRun.SetFontName(const Value: string);
begin
  FFontName := Value;
  if not Value.IsEmpty then
    FStyle.FontName := Value;
end;

function TPowerPointRun.GetFontSize: Integer;
begin
  Result := FFontSize;
end;

procedure TPowerPointRun.SetFontSize(const Value: Integer);
begin
  FFontSize := Value;
  const HasSize = (Value > 0);
  if HasSize then
    FStyle.FontSize := Value;
end;

function TPowerPointRun.GetFontColor: string;
begin
  Result := FFontColor;
end;

procedure TPowerPointRun.SetFontColor(const Value: string);
begin
  FFontColor := Value;
  if not Value.IsEmpty then
    FStyle.Color := Value;
end;

function TPowerPointRun.GetStyle: TPowerPointTextStyle;
begin
  Result := FStyle;
end;

procedure TPowerPointRun.SetStyle(const Style: TPowerPointTextStyle);
begin
  FStyle := Style;
end;

{ TPowerPointParagraph }

constructor TPowerPointParagraph.Create;
begin
  inherited Create;
  FRuns := TList<IPowerPointRun>.Create;
  FFormat := TPowerPointParagraphFormat.Default;
end;

destructor TPowerPointParagraph.Destroy;
begin
  FRuns.Free;
  inherited;
end;

function TPowerPointParagraph.GetText: string;
begin
  Result := '';
  for var Run in FRuns do
    Result := Result + Run.Text;
end;

function TPowerPointParagraph.GetRunCount: Integer;
begin
  Result := FRuns.Count;
end;

function TPowerPointParagraph.GetRun(Index: Integer): IPowerPointRun;
begin
  Result := FRuns[Index];
end;

function TPowerPointParagraph.AddRun(const Text: string): IPowerPointRun;
begin
  Result := TPowerPointRun.Create;
  Result.Text := Text;
  FRuns.Add(Result);
end;

function TPowerPointParagraph.GetBullet: Boolean;
begin
  Result := FBullet;
end;

procedure TPowerPointParagraph.SetBullet(const Value: Boolean);
begin
  FBullet := Value;
end;

function TPowerPointParagraph.GetIndentLevel: Integer;
begin
  Result := FIndentLevel;
end;

procedure TPowerPointParagraph.SetIndentLevel(const Value: Integer);
begin
  FIndentLevel := Value;
end;

function TPowerPointParagraph.GetFormat: TPowerPointParagraphFormat;
begin
  Result := FFormat;
end;

procedure TPowerPointParagraph.SetFormat(const Format: TPowerPointParagraphFormat);
begin
  FFormat := Format;
end;

{ TPowerPointTableCell }

constructor TPowerPointTableCell.Create;
begin
  inherited Create;
  FParagraphs := TList<IPowerPointParagraph>.Create;
  FFill := TPowerPointFill.None;
  for var Side := Low(TPowerPointBorderSide) to High(TPowerPointBorderSide) do
    FBorders[Side] := TPowerPointLine.None;
  FGridSpan := SingleSpan;
  FRowSpan := SingleSpan;
  FAnchor := TPowerPointTextAnchor.Top;
end;

destructor TPowerPointTableCell.Destroy;
begin
  FParagraphs.Free;
  inherited;
end;

function TPowerPointTableCell.GetParagraphCount: Integer;
begin
  Result := FParagraphs.Count;
end;

function TPowerPointTableCell.GetParagraph(Index: Integer): IPowerPointParagraph;
begin
  Result := FParagraphs[Index];
end;

function TPowerPointTableCell.GetText: string;
begin
  var Lines := TList<string>.Create;
  try
    for var Paragraph in FParagraphs do
      Lines.Add(Paragraph.Text);

    Result := string.Join(sLineBreak, Lines.ToArray);
  finally
    Lines.Free;
  end;
end;

function TPowerPointTableCell.GetFill: TPowerPointFill;
begin
  Result := FFill;
end;

function TPowerPointTableCell.GetBorder(Side: TPowerPointBorderSide): TPowerPointLine;
begin
  Result := FBorders[Side];
end;

function TPowerPointTableCell.GetGridSpan: Integer;
begin
  Result := FGridSpan;
end;

function TPowerPointTableCell.GetRowSpan: Integer;
begin
  Result := FRowSpan;
end;

function TPowerPointTableCell.GetIsMerged: Boolean;
begin
  Result := FIsMerged;
end;

function TPowerPointTableCell.GetAnchor: TPowerPointTextAnchor;
begin
  Result := FAnchor;
end;

function TPowerPointTableCell.AddParagraph: TPowerPointParagraph;
begin
  Result := TPowerPointParagraph.Create;
  FParagraphs.Add(Result);
end;

procedure TPowerPointTableCell.SetFill(const Fill: TPowerPointFill);
begin
  FFill := Fill;
end;

procedure TPowerPointTableCell.SetBorder(const Side: TPowerPointBorderSide; const Border: TPowerPointLine);
begin
  FBorders[Side] := Border;
end;

procedure TPowerPointTableCell.SetSpans(const GridSpan, RowSpan: Integer);
begin
  FGridSpan := GridSpan;
  FRowSpan := RowSpan;
end;

procedure TPowerPointTableCell.SetMerged(const IsMerged: Boolean);
begin
  FIsMerged := IsMerged;
end;

procedure TPowerPointTableCell.SetAnchor(const Anchor: TPowerPointTextAnchor);
begin
  FAnchor := Anchor;
end;

{ TPowerPointTable }

constructor TPowerPointTable.Create(const RowCount, ColCount: Integer);
begin
  inherited Create;
  FColCount := ColCount;
  SetLength(FCells, RowCount);
  SetLength(FCellObjects, RowCount);
  SetLength(FRowHeights, RowCount);
  SetLength(FColumnWidths, ColCount);
  for var Row := 0 to RowCount - 1 do
  begin
    SetLength(FCells[Row], ColCount);
    SetLength(FCellObjects[Row], ColCount);
    for var Col := 0 to ColCount - 1 do
      FCellObjects[Row][Col] := TPowerPointTableCell.Create;
  end;
end;

function TPowerPointTable.GetRowCount: Integer;
begin
  Result := Length(FCells);
end;

function TPowerPointTable.GetColCount: Integer;
begin
  Result := FColCount;
end;

function TPowerPointTable.GetCellText(Row, Col: Integer): string;
begin
  Result := FCells[Row][Col];
end;

procedure TPowerPointTable.SetCellText(const Row, Col: Integer; const Text: string);
begin
  FCells[Row][Col] := Text;
end;

function TPowerPointTable.GetCell(Row, Col: Integer): IPowerPointTableCell;
begin
  Result := FCellObjects[Row][Col];
end;

function TPowerPointTable.GetColumnWidth(Col: Integer): Int64;
begin
  Result := FColumnWidths[Col];
end;

function TPowerPointTable.GetRowHeight(Row: Integer): Int64;
begin
  Result := FRowHeights[Row];
end;

procedure TPowerPointTable.SetCell(const Row, Col: Integer; const Cell: IPowerPointTableCell);
begin
  FCellObjects[Row][Col] := Cell;
end;

procedure TPowerPointTable.SetColumnWidth(const Col: Integer; const Width: Int64);
begin
  FColumnWidths[Col] := Width;
end;

procedure TPowerPointTable.SetRowHeight(const Row: Integer; const Height: Int64);
begin
  FRowHeights[Row] := Height;
end;

{ TPowerPointShape }

constructor TPowerPointShape.Create(const Id: Integer; const Name: string; const Kind: TPowerPointShapeKind);
begin
  inherited Create;
  FId := Id;
  FName := Name;
  FKind := Kind;
  FPlaceholderIndex := NoPlaceholder;
  FParagraphs := TList<IPowerPointParagraph>.Create;
  FFormat := TPowerPointShapeFormat.Default;
end;

destructor TPowerPointShape.Destroy;
begin
  FParagraphs.Free;
  inherited;
end;

function TPowerPointShape.GetId: Integer;
begin
  Result := FId;
end;

function TPowerPointShape.GetName: string;
begin
  Result := FName;
end;

function TPowerPointShape.GetKind: TPowerPointShapeKind;
begin
  Result := FKind;
end;

function TPowerPointShape.GetPlaceholderType: string;
begin
  Result := FPlaceholderType;
end;

function TPowerPointShape.GetPlaceholderIndex: Integer;
begin
  Result := FPlaceholderIndex;
end;

function TPowerPointShape.GetHasGeometry: Boolean;
begin
  Result := FHasGeometry;
end;

function TPowerPointShape.GetBounds: TPowerPointBounds;
begin
  if FHasGeometry then
    Result := FBounds
  else
    Result := FInheritedBounds;
end;

function TPowerPointShape.GetHasBounds: Boolean;
begin
  Result := FHasGeometry or FHasInheritedBounds;
end;

function TPowerPointShape.GetFormat: TPowerPointShapeFormat;
begin
  Result := FFormat;
end;

function TPowerPointShape.GetParagraphCount: Integer;
begin
  Result := FParagraphs.Count;
end;

function TPowerPointShape.GetParagraph(Index: Integer): IPowerPointParagraph;
begin
  Result := FParagraphs[Index];
end;

function TPowerPointShape.GetText: string;
begin
  var Lines := TList<string>.Create;
  try
    for var Paragraph in FParagraphs do
      Lines.Add(Paragraph.Text);

    Result := string.Join(sLineBreak, Lines.ToArray);
  finally
    Lines.Free;
  end;
end;

function TPowerPointShape.GetPicture: TPowerPointPicture;
begin
  Result := FPicture;
end;

function TPowerPointShape.GetTable: IPowerPointTable;
begin
  Result := FTable;
end;

function TPowerPointShape.AddParagraph: IPowerPointParagraph;
begin
  Result := TPowerPointParagraph.Create;
  FParagraphs.Add(Result);
end;

function TPowerPointShape.AddParagraph(const Text: string): IPowerPointParagraph;
begin
  Result := AddParagraph;
  Result.AddRun(Text);
end;

procedure TPowerPointShape.SetPlaceholder(const PlaceholderType: string; const PlaceholderIndex: Integer);
begin
  FPlaceholderType := PlaceholderType;
  FPlaceholderIndex := PlaceholderIndex;
end;

procedure TPowerPointShape.SetBounds(const Bounds: TPowerPointBounds);
begin
  FBounds := Bounds;
  FHasGeometry := True;
end;

procedure TPowerPointShape.SetPicture(const Picture: TPowerPointPicture);
begin
  FPicture := Picture;
end;

procedure TPowerPointShape.SetTable(const Table: IPowerPointTable);
begin
  FTable := Table;
end;

procedure TPowerPointShape.SetInheritedBounds(const Bounds: TPowerPointBounds);
begin
  FInheritedBounds := Bounds;
  FHasInheritedBounds := True;
end;

procedure TPowerPointShape.SetFormat(const Format: TPowerPointShapeFormat);
begin
  FFormat := Format;
end;

{ TPowerPointSlide }

constructor TPowerPointSlide.Create;
begin
  inherited Create;
  FParagraphs := TList<IPowerPointParagraph>.Create;
  FShapes := TList<IPowerPointShape>.Create;
  FAddedShapes := TList<IPowerPointShape>.Create;
  FInheritedShapes := TList<IPowerPointShape>.Create;
  FBackground := TPowerPointFill.Solid(WhiteColor);
end;

destructor TPowerPointSlide.Destroy;
begin
  FInheritedShapes.Free;
  FAddedShapes.Free;
  FShapes.Free;
  FParagraphs.Free;
  inherited;
end;

function TPowerPointSlide.GetShapeCount: Integer;
begin
  Result := FShapes.Count;
end;

function TPowerPointSlide.GetShape(Index: Integer): IPowerPointShape;
begin
  Result := FShapes[Index];
end;

function TPowerPointSlide.GetNotes: string;
begin
  Result := FNotes;
end;

procedure TPowerPointSlide.SetNotes(const Value: string);
begin
  FNotes := Value;
end;

procedure TPowerPointSlide.AddShape(const Shape: IPowerPointShape);
begin
  FShapes.Add(Shape);
end;

procedure TPowerPointSlide.AddInheritedShape(const Shape: IPowerPointShape);
begin
  FInheritedShapes.Add(Shape);
end;

function TPowerPointSlide.GetInheritedShapeCount: Integer;
begin
  Result := FInheritedShapes.Count;
end;

function TPowerPointSlide.GetInheritedShape(Index: Integer): IPowerPointShape;
begin
  Result := FInheritedShapes[Index];
end;

function TPowerPointSlide.GetBackground: TPowerPointFill;
begin
  Result := FBackground;
end;

procedure TPowerPointSlide.SetBackground(const Background: TPowerPointFill);
begin
  FBackground := Background;
end;

function TPowerPointSlide.GetAddedShapes: TArray<IPowerPointShape>;
begin
  Result := FAddedShapes.ToArray;
end;

function TPowerPointSlide.NextShapeId: Integer;
begin
  Result := FirstAddedShapeId + FAddedShapes.Count;
end;

procedure TPowerPointSlide.AddCreatedShape(const Shape: IPowerPointShape);
begin
  FShapes.Add(Shape);
  FAddedShapes.Add(Shape);
end;

function TPowerPointSlide.AddTextBox(const Bounds: TPowerPointBounds; const Text: string): IPowerPointShape;
begin
  const Id = NextShapeId;
  const Shape = TPowerPointShape.Create(Id, Format(ShapeNameFormat, [TextBoxNamePrefix, Id - 1]), TPowerPointShapeKind.Text);
  Shape.SetBounds(Bounds);
  Shape.AddParagraph(Text);
  Result := Shape;
  AddCreatedShape(Result);
end;

function TPowerPointSlide.AddPicture(const Bounds: TPowerPointBounds; const Picture: TPowerPointPicture): IPowerPointShape;
begin
  const Id = NextShapeId;
  const Shape = TPowerPointShape.Create(Id, Format(ShapeNameFormat, [PictureNamePrefix, Id - 1]), TPowerPointShapeKind.Picture);
  Shape.SetBounds(Bounds);
  Shape.SetPicture(Picture);
  Result := Shape;
  AddCreatedShape(Result);
end;

function TPowerPointSlide.GetTitle: string;
begin
  Result := FTitle;
end;

procedure TPowerPointSlide.SetTitle(const Value: string);
begin
  FTitle := Value;
end;

function TPowerPointSlide.GetText: string;
begin
  Result := FTitle;
  for var Paragraph in FParagraphs do
  begin
    if Result <> '' then
      Result := Result + sLineBreak;
    Result := Result + Paragraph.Text;
  end;
end;

function TPowerPointSlide.GetParagraphCount: Integer;
begin
  Result := FParagraphs.Count;
end;

function TPowerPointSlide.GetParagraph(Index: Integer): IPowerPointParagraph;
begin
  Result := FParagraphs[Index];
end;

function TPowerPointSlide.AddParagraph: IPowerPointParagraph;
begin
  Result := TPowerPointParagraph.Create;
  FParagraphs.Add(Result);
end;

function TPowerPointSlide.AddParagraph(const Text: string): IPowerPointParagraph;
begin
  Result := AddParagraph;
  Result.AddRun(Text);
end;

{ TPowerPointContent }

constructor TPowerPointContent.Create;
begin
  inherited Create;
  FSlides := TList<IPowerPointSlide>.Create;
  FSections := TList<TPowerPointSection>.Create;
  FMetadata.Clear;
  FSlideSize := TPowerPointSlideSize.Widescreen;
end;

destructor TPowerPointContent.Destroy;
begin
  FSections.Free;
  FSlides.Free;
  inherited;
end;

procedure TPowerPointContent.Clear;
begin
  FSlides.Clear;
  FSections.Clear;
  FMetadata.Clear;
  FSlideSize := TPowerPointSlideSize.Widescreen;
end;

function TPowerPointContent.AddSlide: IPowerPointSlide;
begin
  Result := TPowerPointSlide.Create;
  FSlides.Add(Result);
end;

end.
