unit Office4D.Word;

interface

uses
  System.Classes,
  System.SysUtils,
  System.Generics.Collections,
  Office4D.Metadata,
  Office4D.Package.ReadLimits;

type
  {$SCOPEDENUMS ON}
  TListStyle = (None, Bullet, Numbered);
  TPageOrientation = (Portrait, Landscape);
  TParagraphAlignment = (Left, Center, Right, Justify);
  TLineSpacingRule = (Auto, Exact, AtLeast);
  TBorderStyle = (None, Single, Double, Dashed, Dotted, Thick);
  {$SCOPEDENUMS OFF}

const
  /// The wording of the page number line when none is set.
  DefaultPageNumberFormat = 'Page {page} of {pages}';
  PageNumberToken = '{page}';
  PageCountToken = '{pages}';

type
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
  IWordDocument = interface;

  TWordImage = record
    Data: TBytes;
    Width: Integer;
    Height: Integer;
    Extension: string;
    PartName: string;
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
    function GetKeepWithNext: Boolean;
    procedure SetKeepWithNext(const Value: Boolean);
    function GetShading: string;
    procedure SetShading(const Value: string);
    function GetBorder: TTableBorder;
    procedure SetBorder(const Value: TTableBorder);
    function GetBorderSpace: Integer;
    procedure SetBorderSpace(const Value: Integer);

    /// True keeps the paragraph on the same page as the one after it, so a
    /// heading is never left alone at the bottom of a page.
    property KeepWithNext: Boolean read GetKeepWithNext write SetKeepWithNext;
    /// Background of the whole paragraph, a hex RGB string such as 'F2F2F2';
    /// empty (the default) leaves it unshaded. The shading fills the paragraph
    /// from its left indent to its right indent, not just the text, and
    /// consecutive paragraphs with the same shading, border and indents join
    /// into one block.
    property Shading: string read GetShading write SetShading;
    /// A box round the paragraph (all four sides); a Style of None, the
    /// default, draws none. Consecutive paragraphs with the same border join
    /// into one box.
    property Border: TTableBorder read GetBorder write SetBorder;
    /// Distance in points between the box and the text.
    property BorderSpace: Integer read GetBorderSpace write SetBorderSpace;
    property Text: string read GetText;
    property RunCount: Integer read GetRunCount;
    property Runs[Index: Integer]: IWordRun read GetRun;
    property ListStyle: TListStyle read GetListStyle write SetListStyle;
    property Alignment: TParagraphAlignment read GetAlignment write SetAlignment;
    property LineSpacing: TLineSpacing read GetLineSpacing write SetLineSpacing;
    property Indent: TParagraphIndent read GetIndent write SetIndent;
  end;

  IWordTableCell = interface
    ['{A1B2C3D4-4444-5555-6666-777788889999}']
    function GetText: string;
    procedure SetText(const Value: string);
    function GetShading: string;
    procedure SetShading(const Value: string);
    function GetWidth: Integer;
    procedure SetWidth(const Value: Integer);
    function GetBold: Boolean;
    procedure SetBold(const Value: Boolean);
    function GetItalic: Boolean;
    procedure SetItalic(const Value: Boolean);
    function GetAlignment: TParagraphAlignment;
    procedure SetAlignment(const Value: TParagraphAlignment);
    function GetFontName: string;
    procedure SetFontName(const Value: string);
    function GetFontSize: Integer;
    procedure SetFontSize(const Value: Integer);
    function GetFontColor: string;
    procedure SetFontColor(const Value: string);

    property Text: string read GetText write SetText;
    property Shading: string read GetShading write SetShading;
    property Width: Integer read GetWidth write SetWidth;
    /// Formatting of the cell's text. FontSize is in half-points, as for a run;
    /// 0 keeps the document default. FontColor is a hex RGB string such as 'FF0000'.
    property Bold: Boolean read GetBold write SetBold;
    property Italic: Boolean read GetItalic write SetItalic;
    property Alignment: TParagraphAlignment read GetAlignment write SetAlignment;
    property FontName: string read GetFontName write SetFontName;
    property FontSize: Integer read GetFontSize write SetFontSize;
    property FontColor: string read GetFontColor write SetFontColor;
  end;

  IWordTable = interface
    ['{A1B2C3D4-5555-6666-7777-888899990000}']
    function GetRowCount: Integer;
    function GetColCount: Integer;
    function GetCell(Row, Col: Integer): IWordTableCell;
    function GetBorders: TTableBorders;
    procedure SetBorders(const Value: TTableBorders);
    procedure SetColumnWidths(const Widths: array of Integer);
    function GetHeaderRows: Integer;
    procedure SetHeaderRows(const Value: Integer);
    function GetKeepRowsIntact: Boolean;
    procedure SetKeepRowsIntact(const Value: Boolean);

    property RowCount: Integer read GetRowCount;
    property ColCount: Integer read GetColCount;
    property Cells[Row, Col: Integer]: IWordTableCell read GetCell;
    property Borders: TTableBorders read GetBorders write SetBorders;
    /// The number of leading rows that repeat at the top of every page the table
    /// spans. 0 (the default) repeats nothing.
    property HeaderRows: Integer read GetHeaderRows write SetHeaderRows;
    /// True keeps each row on one page instead of splitting it across a page
    /// break. False (the default) leaves Word's own behavior.
    property KeepRowsIntact: Boolean read GetKeepRowsIntact write SetKeepRowsIntact;
  end;

  IWordHeaderFooter = interface
    ['{A1B2C3D4-6666-7777-8888-999900001111}']
    function GetText: string;
    procedure SetText(const Value: string);
    function GetShowPageNumber: Boolean;
    procedure SetShowPageNumber(const Value: Boolean);
    function GetPageNumberFormat: string;
    procedure SetPageNumberFormat(const Value: string);

    property Text: string read GetText write SetText;
    /// True adds a right-aligned "Page X of Y" line below the text. The header
    /// or footer is written even when Text is empty.
    property ShowPageNumber: Boolean read GetShowPageNumber write SetShowPageNumber;
    /// The wording of that line, so that it can be translated. {page} stands for
    /// the page number and {pages} for the page count. An empty string restores
    /// DefaultPageNumberFormat. A format with neither is written as it is, and
    /// is read back as text.
    property PageNumberFormat: string read GetPageNumberFormat write SetPageNumberFormat;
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

    function GetImageCount: Integer;
    function GetImage(const Index: Integer): TWordImage;
    function GetReadLimits: TPackageReadLimits;
    procedure SetReadLimits(const Value: TPackageReadLimits);

    property Text: string read GetText;
    property Metadata: TDocumentMetadata read GetMetadata;
    property ParagraphCount: Integer read GetParagraphCount;
    property Paragraphs[Index: Integer]: IWordParagraph read GetParagraph;
    property TableCount: Integer read GetTableCount;
    property Tables[Index: Integer]: IWordTable read GetTable;
    property ImageCount: Integer read GetImageCount;
    property Images[const Index: Integer]: TWordImage read GetImage;
    property ReadLimits: TPackageReadLimits read GetReadLimits write SetReadLimits;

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
