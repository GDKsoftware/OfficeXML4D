unit Office4D.Word;

interface

uses
  System.Classes,
  System.SysUtils,
  System.Generics.Collections,
  Office4D.Metadata;

type
  {$SCOPEDENUMS ON}
  TListStyle = (None, Bullet, Numbered);
  TPageOrientation = (Portrait, Landscape);
  TParagraphAlignment = (Left, Center, Right, Justify);
  TLineSpacingRule = (Auto, Exact, AtLeast);
  TBorderStyle = (None, Single, Double, Dashed, Dotted, Thick);
  TWordBodyItemKind = (Paragraph, Table);
  {$SCOPEDENUMS OFF}

  /// <summary>
  /// Style ids of the paragraph styles the writer defines in styles.xml.
  /// Assign one to IWordParagraph.StyleId; Heading1 to Heading3 read back
  /// with outline levels 0 to 2.
  /// </summary>
  TWordStyleId = record
  public const
    Normal = 'Normal';
    Heading1 = 'Heading1';
    Heading2 = 'Heading2';
    Heading3 = 'Heading3';
  end;

  TLineSpacing = record
    Line: Integer;
    Rule: TLineSpacingRule;
    Before: Integer;
    After: Integer;
    class function Create(ALine: Integer; ARule: TLineSpacingRule; ABefore, AAfter: Integer): TLineSpacing; static;
    class function Single: TLineSpacing; static;
    class function OneAndHalf: TLineSpacing; static;
    class function Double: TLineSpacing; static;
  end;

  TParagraphIndent = record
    Left: Integer;
    Right: Integer;
    FirstLine: Integer;
    class function Create(ALeft, ARight, AFirstLine: Integer): TParagraphIndent; static;
    class function HalfInch: TParagraphIndent; static;
  end;

  TTableBorder = record
    Style: TBorderStyle;
    Width: Integer;
    Color: string;
    class function Create(AStyle: TBorderStyle; AWidth: Integer; const AColor: string): TTableBorder; static;
    class function Default: TTableBorder; static;
    class function None: TTableBorder; static;
  end;

  TTableBorders = record
    Top: TTableBorder;
    Bottom: TTableBorder;
    Left: TTableBorder;
    Right: TTableBorder;
    InsideH: TTableBorder;
    InsideV: TTableBorder;
    class function Box(const Border: TTableBorder): TTableBorders; static;
    class function All(const Border: TTableBorder): TTableBorders; static;
    class function None: TTableBorders; static;
  end;

  TPageMargins = record
    Top: Integer;
    Bottom: Integer;
    Left: Integer;
    Right: Integer;
    class function Create(const Top, Bottom, Left, Right: Integer): TPageMargins; static;
  end;

  IWordRun = interface;
  IWordParagraph = interface;
  IWordTableCell = interface;
  IWordTable = interface;
  IWordHeaderFooter = interface;
  IWordBodyItem = interface;
  IWordDocument = interface;

  TWordImage = record
    Data: TBytes;
    Width: Integer;
    Height: Integer;
    Extension: string;
    class function Create(const AData: TBytes; const AExtension: string; AWidth, AHeight: Integer): TWordImage; static;
  end;

  IWordRun = interface
    ['{A1B2C3D4-1111-2222-3333-444455556666}']
    function GetText: string;
    procedure SetText(const Value: string);
    function GetBold: Boolean;
    procedure SetBold(const Value: Boolean);
    function GetItalic: Boolean;
    procedure SetItalic(const Value: Boolean);
    function GetUnderline: Boolean;
    procedure SetUnderline(const Value: Boolean);
    function GetHyperlink: string;
    procedure SetHyperlink(const Value: string);
    function GetFontName: string;
    procedure SetFontName(const Value: string);
    function GetFontSize: Integer;
    procedure SetFontSize(const Value: Integer);
    function GetFontColor: string;
    procedure SetFontColor(const Value: string);
    function GetImage: TWordImage;
    function HasImage: Boolean;
    procedure AddImage(const AData: TBytes; const AExtension: string; AWidthPx, AHeightPx: Integer);

    property Text: string read GetText write SetText;
    property Bold: Boolean read GetBold write SetBold;
    property Italic: Boolean read GetItalic write SetItalic;
    property Underline: Boolean read GetUnderline write SetUnderline;
    property Hyperlink: string read GetHyperlink write SetHyperlink;
    property FontName: string read GetFontName write SetFontName;
    property FontSize: Integer read GetFontSize write SetFontSize;
    property FontColor: string read GetFontColor write SetFontColor;
    property Image: TWordImage read GetImage;
  end;

  IWordParagraph = interface
    ['{A1B2C3D4-2222-3333-4444-555566667777}']
    function GetText: string;
    function GetRunCount: Integer;
    function GetRun(Index: Integer): IWordRun;
    function AddRun(const Text: string): IWordRun;
    procedure AddLineBreak;
    procedure AddTab;
    procedure AddPageBreak;
    function GetListStyle: TListStyle;
    procedure SetListStyle(const Value: TListStyle);
    function GetAlignment: TParagraphAlignment;
    procedure SetAlignment(const Value: TParagraphAlignment);
    function GetLineSpacing: TLineSpacing;
    procedure SetLineSpacing(const Value: TLineSpacing);
    function GetIndent: TParagraphIndent;
    procedure SetIndent(const Value: TParagraphIndent);
    function GetStyleId: string;
    procedure SetStyleId(const Value: string);
    function GetOutlineLevel: Integer;
    function GetListLevel: Integer;

    property Text: string read GetText;
    property RunCount: Integer read GetRunCount;
    property Runs[Index: Integer]: IWordRun read GetRun;
    property ListStyle: TListStyle read GetListStyle write SetListStyle;
    property Alignment: TParagraphAlignment read GetAlignment write SetAlignment;
    property LineSpacing: TLineSpacing read GetLineSpacing write SetLineSpacing;
    property Indent: TParagraphIndent read GetIndent write SetIndent;

    /// <summary>
    /// The paragraph style (w:pStyle) as the document names it, for example
    /// Heading1, or Kop1 in a document from a Dutch Word. Empty for the
    /// default paragraph style. The writer emits it as w:pStyle.
    /// </summary>
    property StyleId: string read GetStyleId write SetStyleId;

    /// <summary>
    /// The outline level as read: 0 for a level 1 heading, 1 for level 2 and
    /// so on, -1 for body text. It comes from w:outlineLvl on the paragraph
    /// or its style chain, or from the built-in heading style the style is.
    /// Paragraphs built in code report -1 until the document is read back.
    /// </summary>
    property OutlineLevel: Integer read GetOutlineLevel;

    /// <summary>
    /// The list level (w:ilvl) of a list paragraph as read, 0 for the outer
    /// level.
    /// </summary>
    property ListLevel: Integer read GetListLevel;
  end;

  IWordTableCell = interface
    ['{A1B2C3D4-4444-5555-6666-777788889999}']
    function GetText: string;
    procedure SetText(const Value: string);
    function GetShading: string;
    procedure SetShading(const Value: string);
    function GetWidth: Integer;
    procedure SetWidth(const Value: Integer);

    property Text: string read GetText write SetText;
    property Shading: string read GetShading write SetShading;
    property Width: Integer read GetWidth write SetWidth;
  end;

  IWordTable = interface
    ['{A1B2C3D4-5555-6666-7777-888899990000}']
    function GetRowCount: Integer;
    function GetColCount: Integer;
    function GetCell(Row, Col: Integer): IWordTableCell;
    function GetBorders: TTableBorders;
    procedure SetBorders(const Value: TTableBorders);
    procedure SetColumnWidths(const Widths: array of Integer);

    property RowCount: Integer read GetRowCount;
    property ColCount: Integer read GetColCount;
    property Cells[Row, Col: Integer]: IWordTableCell read GetCell;
    property Borders: TTableBorders read GetBorders write SetBorders;
  end;

  IWordHeaderFooter = interface
    ['{A1B2C3D4-6666-7777-8888-999900001111}']
    function GetText: string;
    procedure SetText(const Value: string);

    property Text: string read GetText write SetText;
  end;

  /// <summary>
  /// One top-level element of the document body: a paragraph or a table.
  /// Paragraph is nil for a table item and Table is nil for a paragraph item.
  /// </summary>
  IWordBodyItem = interface
    ['{A1B2C3D4-7777-8888-9999-000011112222}']
    function GetKind: TWordBodyItemKind;
    function GetParagraph: IWordParagraph;
    function GetTable: IWordTable;

    property Kind: TWordBodyItemKind read GetKind;
    property Paragraph: IWordParagraph read GetParagraph;
    property Table: IWordTable read GetTable;
  end;

  IWordDocument = interface
    ['{A1B2C3D4-3333-4444-5555-666677778888}']
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromStream(const Stream: TStream);
    procedure SaveToFile(const FileName: string);
    procedure SaveToStream(const Stream: TStream);

    function GetText: string;
    function GetMetadata: TDocumentMetadata;

    function GetParagraphCount: Integer;
    function GetParagraph(Index: Integer): IWordParagraph;
    function AddParagraph: IWordParagraph;

    function GetTableCount: Integer;
    function GetTable(Index: Integer): IWordTable;
    function AddTable(const Rows, Cols: Integer): IWordTable;

    property Text: string read GetText;
    property Metadata: TDocumentMetadata read GetMetadata;
    property ParagraphCount: Integer read GetParagraphCount;
    property Paragraphs[Index: Integer]: IWordParagraph read GetParagraph;
    property TableCount: Integer read GetTableCount;
    property Tables[Index: Integer]: IWordTable read GetTable;

    function GetBody: TArray<IWordBodyItem>;

    /// <summary>
    /// The paragraphs and tables of the body in document order. The
    /// paragraphs inside table cells belong to their table and are neither
    /// here nor in Paragraphs; the cell text is in the table's cells.
    /// </summary>
    property Body: TArray<IWordBodyItem> read GetBody;

    function GetPageOrientation: TPageOrientation;
    procedure SetPageOrientation(const Value: TPageOrientation);
    function GetPageMargins: TPageMargins;
    procedure SetPageMargins(const Value: TPageMargins);
    function GetHeader: IWordHeaderFooter;
    function GetFooter: IWordHeaderFooter;

    property PageOrientation: TPageOrientation read GetPageOrientation write SetPageOrientation;
    property PageMargins: TPageMargins read GetPageMargins write SetPageMargins;
    property Header: IWordHeaderFooter read GetHeader;
    property Footer: IWordHeaderFooter read GetFooter;
  end;

  TWordDocumentFactory = class
  public
    class function CreateDocument: IWordDocument;
  end;

implementation

uses
  Office4D.Word.Document;

class function TWordDocumentFactory.CreateDocument: IWordDocument;
begin
  Result := TWordDocument.Create;
end;

{ TPageMargins }

class function TPageMargins.Create(const Top, Bottom, Left, Right: Integer): TPageMargins;
begin
  Result.Top := Top;
  Result.Bottom := Bottom;
  Result.Left := Left;
  Result.Right := Right;
end;

{ TLineSpacing }

class function TLineSpacing.Create(ALine: Integer; ARule: TLineSpacingRule; ABefore, AAfter: Integer): TLineSpacing;
begin
  Result.Line := ALine;
  Result.Rule := ARule;
  Result.Before := ABefore;
  Result.After := AAfter;
end;

class function TLineSpacing.Single: TLineSpacing;
begin
  Result := TLineSpacing.Create(240, TLineSpacingRule.Auto, 0, 0);
end;

class function TLineSpacing.OneAndHalf: TLineSpacing;
begin
  Result := TLineSpacing.Create(360, TLineSpacingRule.Auto, 0, 0);
end;

class function TLineSpacing.Double: TLineSpacing;
begin
  Result := TLineSpacing.Create(480, TLineSpacingRule.Auto, 0, 0);
end;

{ TParagraphIndent }

class function TParagraphIndent.Create(ALeft, ARight, AFirstLine: Integer): TParagraphIndent;
begin
  Result.Left := ALeft;
  Result.Right := ARight;
  Result.FirstLine := AFirstLine;
end;

class function TParagraphIndent.HalfInch: TParagraphIndent;
begin
  Result := TParagraphIndent.Create(720, 0, 0);
end;

{ TTableBorder }

class function TTableBorder.Create(AStyle: TBorderStyle; AWidth: Integer; const AColor: string): TTableBorder;
begin
  Result.Style := AStyle;
  Result.Width := AWidth;
  Result.Color := AColor;
end;

class function TTableBorder.Default: TTableBorder;
begin
  Result := TTableBorder.Create(TBorderStyle.Single, 4, '000000');
end;

class function TTableBorder.None: TTableBorder;
begin
  Result := TTableBorder.Create(TBorderStyle.None, 0, '');
end;

{ TTableBorders }

class function TTableBorders.Box(const Border: TTableBorder): TTableBorders;
begin
  Result.Top := Border;
  Result.Bottom := Border;
  Result.Left := Border;
  Result.Right := Border;
  Result.InsideH := TTableBorder.None;
  Result.InsideV := TTableBorder.None;
end;

class function TTableBorders.All(const Border: TTableBorder): TTableBorders;
begin
  Result.Top := Border;
  Result.Bottom := Border;
  Result.Left := Border;
  Result.Right := Border;
  Result.InsideH := Border;
  Result.InsideV := Border;
end;

class function TTableBorders.None: TTableBorders;
begin
  Result.Top := TTableBorder.None;
  Result.Bottom := TTableBorder.None;
  Result.Left := TTableBorder.None;
  Result.Right := TTableBorder.None;
  Result.InsideH := TTableBorder.None;
  Result.InsideV := TTableBorder.None;
end;

{ TWordImage }

class function TWordImage.Create(const AData: TBytes; const AExtension: string; AWidth, AHeight: Integer): TWordImage;
begin
  Result.Data := AData;
  Result.Extension := AExtension;
  Result.Width := AWidth;
  Result.Height := AHeight;
end;

end.
