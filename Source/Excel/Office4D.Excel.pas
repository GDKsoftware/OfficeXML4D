unit Office4D.Excel;

interface

uses
  System.Classes,
  System.Generics.Collections,
  System.SysUtils,
  Office4D.Metadata,
  Office4D.Package.ReadLimits;

type
  {$SCOPEDENUMS ON}
  TExcelBorderStyle = (None, Thin, Medium, Thick, Dashed, Dotted, Double);
  TExcelHAlign = (None, Left, Center, Right, Justify);
  TExcelVAlign = (None, Top, Center, Bottom);
  TExcelBorderSide = (Top, Right, Bottom, Left);
  TExcelBorderSides = set of TExcelBorderSide;
  // VeryHidden sheets can only be made visible again through code (or the VBA editor),
  // not through the Excel UI.
  TExcelSheetVisibility = (Visible, Hidden, VeryHidden);
  TExcelFontStyle = (Bold, Italic, Underline, Strikeout);
  TExcelFontStyles = set of TExcelFontStyle;
  /// The kind of result a formula cell caches. Text and Error are read through
  /// AsString, Boolean through AsBoolean and Number through AsFloat.
  TExcelCachedValueType = (None, Number, Text, Boolean, Error);
  /// Default writes no orientation, so the spreadsheet application uses its own (portrait).
  TExcelPageOrientation = (Default, Portrait, Landscape);
  {$SCOPEDENUMS OFF}

  /// Print margins of a sheet in inches, as SpreadsheetML stores them. Header and
  /// Footer are the distances from the page edge to the header and footer.
  TExcelPageMargins = record
    Left: Double;
    Right: Double;
    Top: Double;
    Bottom: Double;
    Header: Double;
    Footer: Double;

    class function Create(const Left, Right, Top, Bottom, Header, Footer: Double): TExcelPageMargins; static;
    /// Excel's "Normal" margins: 0.7" left and right, 0.75" top and bottom, 0.3" header and footer.
    class function Normal: TExcelPageMargins; static;
  end;

  IExcelCell = interface;
  IExcelSheet = interface;
  IExcelWorkbook = interface;

  IExcelCell = interface
    ['{B8E7F3A1-4D2C-4E8F-9A1B-3C5D7E9F0A2B}']
    function GetAsString: string;
    procedure SetAsString(const Value: string);
    function GetAsFloat: Double;
    procedure SetAsFloat(const Value: Double);
    function GetAsBoolean: Boolean;
    procedure SetAsBoolean(const Value: Boolean);
    function GetAsDateTime: TDateTime;
    procedure SetAsDateTime(const Value: TDateTime);
    function GetFormula: string;
    function GetHasFormula: Boolean;
    /// Sets a formula with its cached value. The library does not evaluate the
    /// formula; the caller supplies a result of the type the formula returns.
    procedure SetFormula(const Formula: string; const CachedValue: Double); overload;
    procedure SetFormula(const Formula: string; const CachedValue: string); overload;
    procedure SetFormula(const Formula: string; const CachedValue: Boolean); overload;
    /// Sets a formula without a cached value, so the cell is saved without one.
    procedure SetFormula(const Formula: string); overload;
    function GetHasCachedValue: Boolean;
    function GetCachedValueType: TExcelCachedValueType;
    /// Replaces the cached value of a formula cell: the result a spreadsheet
    /// application shows until it recalculates. The library does not evaluate
    /// the formula; the caller supplies a result of the type the formula
    /// returns. Raises EExcelWorkbookException on a cell without a formula.
    procedure SetCachedValue(const Value: Double); overload;
    procedure SetCachedValue(const Value: string); overload;
    procedure SetCachedValue(const Value: Boolean); overload;
    /// Caches an error result such as #N/A or #DIV/0! for a formula cell. The
    /// library does not evaluate the formula or check the error code; the caller
    /// supplies the error the formula returns. Raises EExcelWorkbookException on
    /// a cell without a formula.
    procedure SetCachedError(const Error: string);
    /// Drops the cached value of a formula cell, so the formula is saved without
    /// one. Raises EExcelWorkbookException on a cell without a formula.
    procedure ClearCachedValue;
    function GetBold: Boolean;
    procedure SetBold(const Value: Boolean);
    function GetItalic: Boolean;
    procedure SetItalic(const Value: Boolean);
    function GetUnderline: Boolean;
    procedure SetUnderline(const Value: Boolean);
    function GetStrikeout: Boolean;
    procedure SetStrikeout(const Value: Boolean);
    function GetFontName: string;
    procedure SetFontName(const Value: string);
    function GetFontSize: Double;
    procedure SetFontSize(const Value: Double);
    function GetBackgroundColor: Cardinal;
    procedure SetBackgroundColor(const Value: Cardinal);
    function GetNumberFormat: string;
    procedure SetNumberFormat(const Value: string);
    function GetBorderStyle(ASides: TExcelBorderSides): TExcelBorderStyle;
    procedure SetBorderStyle(ASides: TExcelBorderSides; const Value: TExcelBorderStyle);
    function GetBorderColor(ASides: TExcelBorderSides): Cardinal;
    procedure SetBorderColor(ASides: TExcelBorderSides; const Value: Cardinal);
    function GetHAlign: TExcelHAlign;
    procedure SetHAlign(const Value: TExcelHAlign);
    function GetVAlign: TExcelVAlign;
    procedure SetVAlign(const Value: TExcelVAlign);
    function GetWrapText: Boolean;
    procedure SetWrapText(const Value: Boolean);
    function GetFontColor: Cardinal;
    procedure SetFontColor(const Value: Cardinal);
    function GetFontStyle: TExcelFontStyles;
    procedure SetFontStyle(const Value: TExcelFontStyles);

    property AsString: string read GetAsString write SetAsString;
    property AsFloat: Double read GetAsFloat write SetAsFloat;
    property AsBoolean: Boolean read GetAsBoolean write SetAsBoolean;
    property AsDateTime: TDateTime read GetAsDateTime write SetAsDateTime;
    property Formula: string read GetFormula;
    property HasFormula: Boolean read GetHasFormula;
    /// True for a formula cell that carries a cached value. False for a cell
    /// without a formula.
    property HasCachedValue: Boolean read GetHasCachedValue;
    /// The kind of cached value, which tells through which property to read it.
    /// None for a cell without a formula or without a cached value.
    property CachedValueType: TExcelCachedValueType read GetCachedValueType;
    property Bold: Boolean read GetBold write SetBold;
    property Italic: Boolean read GetItalic write SetItalic;
    property Underline: Boolean read GetUnderline write SetUnderline;
    property Strikeout: Boolean read GetStrikeout write SetStrikeout;
    property FontName: string read GetFontName write SetFontName;
    property FontSize: Double read GetFontSize write SetFontSize;
    property BackgroundColor: Cardinal read GetBackgroundColor write SetBackgroundColor;
    property NumberFormat: string read GetNumberFormat write SetNumberFormat;
    property BorderStyle[ASides: TExcelBorderSides]: TExcelBorderStyle read GetBorderStyle write SetBorderStyle;
    property BorderColor[ASides: TExcelBorderSides]: Cardinal read GetBorderColor write SetBorderColor;
    property HAlign: TExcelHAlign read GetHAlign write SetHAlign;
    property VAlign: TExcelVAlign read GetVAlign write SetVAlign;
    property WrapText: Boolean read GetWrapText write SetWrapText;
    property FontColor: Cardinal read GetFontColor write SetFontColor;
    property FontStyle: TExcelFontStyles read GetFontStyle write SetFontStyle;
  end;

  IExcelSheet = interface
    ['{C9F8A4B2-5E3D-4F9A-AB2C-4D6E8F0A1B3C}']
    function GetName: string;
    function GetCell(const Address: string): IExcelCell;

    procedure SetColumnWidth(const Column: string; const Width: Double);
    function GetColumnWidth(const Column: string): Double;

    procedure SetRowHeight(const Row: Integer; const Height: Double);
    function GetRowHeight(const Row: Integer): Double;

    procedure MergeCells(const Range: string);
    function GetMergedRanges: TArray<string>;

    function GetVisibility: TExcelSheetVisibility;
    procedure SetVisibility(const Value: TExcelSheetVisibility);

    procedure FreezePanes(const TopLeftCell: string);
    procedure UnfreezePanes;
    function GetFrozenRows: Integer;
    function GetFrozenColumns: Integer;

    function GetNote(const Address: string): string;
    procedure SetNote(const Address: string; const Value: string);

    function GetPageOrientation: TExcelPageOrientation;
    procedure SetPageOrientation(const Value: TExcelPageOrientation);
    function GetPageMargins: TExcelPageMargins;
    procedure SetPageMargins(const Value: TExcelPageMargins);
    function GetHasPageMargins: Boolean;
    function GetFitToPageWidth: Boolean;
    procedure SetFitToPageWidth(const Value: Boolean);

    procedure ClearColumn(const Column: string);
    procedure ClearRow(const Row: Integer);
    procedure DeleteColumn(const Column: string);
    procedure DeleteRow(const Row: Integer);

    /// Drops the cached value of every formula cell in the sheet.
    procedure ClearCachedValues;

    function GetCells: TDictionary<string, IExcelCell>;

    function GetLastRow: Integer;
    function GetLastColumn: Integer;
    function GetUsedRange: string;

    property Name: string read GetName;
    property Cell[const Address: string]: IExcelCell read GetCell;
    property Cells: TDictionary<string, IExcelCell> read GetCells;
    property Visibility: TExcelSheetVisibility read GetVisibility write SetVisibility;
    property FrozenRows: Integer read GetFrozenRows;
    property FrozenColumns: Integer read GetFrozenColumns;
    property Note[const Address: string]: string read GetNote write SetNote;
    /// The paper orientation when the sheet is printed.
    property PageOrientation: TExcelPageOrientation read GetPageOrientation write SetPageOrientation;
    /// The print margins. Until they are set, HasPageMargins is False, PageMargins
    /// returns TExcelPageMargins.Normal and the file carries no margins.
    property PageMargins: TExcelPageMargins read GetPageMargins write SetPageMargins;
    property HasPageMargins: Boolean read GetHasPageMargins;
    /// Shrinks the printout so all columns fit on one page width; the rows continue
    /// on as many pages as needed.
    property FitToPageWidth: Boolean read GetFitToPageWidth write SetFitToPageWidth;
    /// Extent of the populated area, derived from the cells present in the sheet.
    /// LastRow and LastColumn are 1-based and 0 for an empty sheet; UsedRange is an
    /// A1-style range such as 'B2:D10' and '' for an empty sheet.
    property LastRow: Integer read GetLastRow;
    property LastColumn: Integer read GetLastColumn;
    property UsedRange: string read GetUsedRange;
  end;

  IExcelWorkbook = interface
    ['{D0A9B5C3-6F4E-5AAB-BC3D-5E7F9A1B2C4D}']
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromStream(const Stream: TStream);
    procedure SaveToFile(const FileName: string);
    procedure SaveToStream(const Stream: TStream);

    function GetSheetCount: Integer;
    function GetSheet(Index: Integer): IExcelSheet;
    function GetSheetByName(const Name: string): IExcelSheet;
    function GetMetadata: TDocumentMetadata;
    function GetRecalculateOnLoad: Boolean;
    procedure SetRecalculateOnLoad(const Value: Boolean);
    function GetReadLimits: TPackageReadLimits;
    procedure SetReadLimits(const Value: TPackageReadLimits);

    function AddSheet(const Name: string): IExcelSheet;
    procedure RemoveSheet(Index: Integer);
    procedure RemoveSheetByName(const Name: string);

    /// Drops the cached value of every formula cell on every sheet.
    procedure ClearCachedValues;

    property SheetCount: Integer read GetSheetCount;
    property Sheets[Index: Integer]: IExcelSheet read GetSheet;
    function SheetByName(const Name: string): IExcelSheet;
    property Metadata: TDocumentMetadata read GetMetadata;
    /// When True (the default), a workbook that contains formulas asks Excel to
    /// recalculate on load so cached formula results never show stale values.
    /// Excel then treats the file as modified and prompts to save on close, even
    /// when nothing was edited. Set to False to keep the cached values as written.
    property RecalculateOnLoad: Boolean read GetRecalculateOnLoad write SetRecalculateOnLoad;
    property ReadLimits: TPackageReadLimits read GetReadLimits write SetReadLimits;
  end;

  TExcelWorkbookFactory = class
  public
    class function Create: IExcelWorkbook;
  end;

const
  AllBorderSides: TExcelBorderSides = [TExcelBorderSide.Top, TExcelBorderSide.Right, TExcelBorderSide.Bottom, TExcelBorderSide.Left];

implementation

uses
  Office4D.Excel.Workbook;

{ TExcelPageMargins }

class function TExcelPageMargins.Create(const Left, Right, Top, Bottom, Header, Footer: Double): TExcelPageMargins;
begin
  Result.Left := Left;
  Result.Right := Right;
  Result.Top := Top;
  Result.Bottom := Bottom;
  Result.Header := Header;
  Result.Footer := Footer;
end;

class function TExcelPageMargins.Normal: TExcelPageMargins;
begin
  Result := Create(0.7, 0.7, 0.75, 0.75, 0.3, 0.3);
end;

{ TExcelWorkbookFactory }

class function TExcelWorkbookFactory.Create: IExcelWorkbook;
begin
  Result := TExcelWorkbook.Create;
end;

end.
