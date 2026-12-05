unit Office4D.PowerPoint.Tables;

interface

uses
  Office4D.Xml,
  Office4D.PowerPoint,
  Office4D.PowerPoint.Model,
  Office4D.PowerPoint.Parts,
  Office4D.PowerPoint.Colors,
  Office4D.PowerPoint.Fills,
  Office4D.PowerPoint.Paragraphs;

type
  /// <summary>
  /// The table options of a:tblPr: which parts of the table style apply.
  /// </summary>
  TPowerPointTableOptions = record
  public
    FirstRow: Boolean;
    LastRow: Boolean;
    FirstColumn: Boolean;
    LastColumn: Boolean;
    BandRows: Boolean;
    BandColumns: Boolean;
  end;

  /// <summary>
  /// One part of a table style (a:wholeTbl, a:firstRow, a:band1H, ...) and
  /// the cells it covers, so a cell on its edge takes the part's outer
  /// borders and a cell inside it the inner ones.
  /// </summary>
  TPowerPointTableStylePart = record
  public
    Element: TXmlElement;
    FirstRow: Integer;
    LastRow: Integer;
    FirstColumn: Integer;
    LastColumn: Integer;
  end;

  /// <summary>
  /// Reads an a:tbl into a TPowerPointTable: the text of every cell, the
  /// column widths and row heights, merged cells, and per cell the fill,
  /// border and text formatting from the cell itself or from the table style
  /// (ppt/tableStyles.xml) the table names, with its first row, last row,
  /// first and last column and banding options.
  /// </summary>
  TPowerPointTableReader = class
  private
    FFills: TPowerPointFillReader;
    FParagraphs: TPowerPointParagraphReader;
    FTableStylesXml: string;
    FBaseLevels: TPowerPointLevelChain;
    FPart: TPowerPointPart;
    FStyleXml: string;
    FOptions: TPowerPointTableOptions;
    FRowCount: Integer;
    FColumnCount: Integer;

    procedure ReadTableProperties(const TableXml: string);
    procedure ReadGrid(const TableXml: string; const Table: TPowerPointTable);
    procedure ReadCell(const CellElement: TXmlElement; const Row, Column: Integer; const Table: TPowerPointTable);
    function StyleParts(const Row, Column: Integer): TArray<TPowerPointTableStylePart>;
    function StylePart(const Name: string; const FirstRow, LastRow, FirstColumn, LastColumn: Integer): TArray<TPowerPointTableStylePart>;
    function CellFill(const CellProperties: string; const HasProperties: Boolean;
                      const Parts: TArray<TPowerPointTableStylePart>): TPowerPointFill;
    function CellBorder(const CellProperties: string; const HasProperties: Boolean; const Parts: TArray<TPowerPointTableStylePart>;
                        const Row, Column: Integer; const Side: TPowerPointBorderSide): TPowerPointLine;
    function TextLevel(const Parts: TArray<TPowerPointTableStylePart>): TXmlElement;
    class function StyleBorderName(const Part: TPowerPointTableStylePart; const Row, Column: Integer;
                                   const Side: TPowerPointBorderSide): string; static;
    class function CellText(const CellXml: string): string; static;
    class function Anchor(const Value: string): TPowerPointTextAnchor; static;
    class function RawXml(const Element: TXmlElement): string; static;
  public
    /// <summary>
    /// Fills, Paragraphs and Part stay owned by the caller. TableStylesXml is
    /// the content of ppt/tableStyles.xml, empty when the presentation has
    /// none. BaseLevels gives the level elements table text starts from.
    /// </summary>
    constructor Create(const Fills: TPowerPointFillReader; const Paragraphs: TPowerPointParagraphReader;
                       const TableStylesXml: string; const BaseLevels: TPowerPointLevelChain;
                       const Part: TPowerPointPart);

    function Read(const TableXml: string): IPowerPointTable;
  end;

implementation

uses
  System.SysUtils,
  System.StrUtils,
  System.Generics.Collections,
  Office4D.PowerPoint.XmlChildren;

const
  ElementTableProperties = 'a:tblPr';
  ElementTableStyleId = 'a:tableStyleId';
  ElementTableStyle = 'a:tblStyle';
  ElementGrid = 'a:tblGrid';
  ElementGridColumn = 'a:gridCol';
  ElementRow = 'a:tr';
  ElementCell = 'a:tc';
  ElementTextBody = 'a:txBody';
  ElementParagraph = 'a:p';
  ElementCellProperties = 'a:tcPr';
  ElementCellStyle = 'a:tcStyle';
  ElementCellTextStyle = 'a:tcTxStyle';
  ElementCellBorders = 'a:tcBdr';
  ElementStyleFill = 'a:fill';
  ElementStyleFillReference = 'a:fillRef';
  ElementFontReference = 'a:fontRef';

  StyleWholeTable = 'a:wholeTbl';
  StyleBand1Horizontal = 'a:band1H';
  StyleBand2Horizontal = 'a:band2H';
  StyleBand1Vertical = 'a:band1V';
  StyleBand2Vertical = 'a:band2V';
  StyleFirstRow = 'a:firstRow';
  StyleLastRow = 'a:lastRow';
  StyleFirstColumn = 'a:firstCol';
  StyleLastColumn = 'a:lastCol';

  CellBorderNames: array[TPowerPointBorderSide] of string = ('a:lnL', 'a:lnT', 'a:lnR', 'a:lnB');
  StyleBorderLeft = 'a:left';
  StyleBorderRight = 'a:right';
  StyleBorderTop = 'a:top';
  StyleBorderBottom = 'a:bottom';
  StyleBorderInsideHorizontal = 'a:insideH';
  StyleBorderInsideVertical = 'a:insideV';

  AttributeStyleId = 'styleId';
  AttributeWidth = 'w';
  AttributeHeight = 'h';
  AttributeGridSpan = 'gridSpan';
  AttributeRowSpan = 'rowSpan';
  AttributeHorizontalMerge = 'hMerge';
  AttributeVerticalMerge = 'vMerge';
  AttributeAnchor = 'anchor';
  AttributeBold = 'b';
  AttributeItalic = 'i';
  AttributeFirstRow = 'firstRow';
  AttributeLastRow = 'lastRow';
  AttributeFirstColumn = 'firstCol';
  AttributeLastColumn = 'lastCol';
  AttributeBandRow = 'bandRow';
  AttributeBandColumn = 'bandCol';

  StyleOn = 'on';
  DefaultRunPropertiesFormat = '<a:defRPr%s>%s</a:defRPr>';
  SolidFillFormat = '<a:solidFill>%s</a:solidFill>';
  AttributeFormat = ' %s="%s"';
  TextLevelOpenTag = '<a:lvl1pPr>';

{ TPowerPointTableReader }

constructor TPowerPointTableReader.Create(const Fills: TPowerPointFillReader; const Paragraphs: TPowerPointParagraphReader;
                                          const TableStylesXml: string; const BaseLevels: TPowerPointLevelChain;
                                          const Part: TPowerPointPart);
begin
  inherited Create;
  FFills := Fills;
  FParagraphs := Paragraphs;
  FTableStylesXml := TableStylesXml;
  FBaseLevels := BaseLevels;
  FPart := Part;
end;

function TPowerPointTableReader.Read(const TableXml: string): IPowerPointTable;
begin
  const Rows = TXmlChildren.Named(TableXml, ElementRow);

  FRowCount := Length(Rows);
  FColumnCount := 0;
  for var Row in Rows do
  begin
    const CellCount = Length(TXmlChildren.Named(Row.Inner, ElementCell));
    if CellCount > FColumnCount then
      FColumnCount := CellCount;
  end;

  ReadTableProperties(TableXml);

  const Table = TPowerPointTable.Create(FRowCount, FColumnCount);
  Result := Table;
  ReadGrid(TableXml, Table);

  for var RowIndex := 0 to High(Rows) do
  begin
    Table.SetRowHeight(RowIndex, StrToInt64Def(Rows[RowIndex].Attribute(AttributeHeight), 0));

    const Cells = TXmlChildren.Named(Rows[RowIndex].Inner, ElementCell);
    for var ColumnIndex := 0 to High(Cells) do
    begin
      Table.SetCellText(RowIndex, ColumnIndex, CellText(Cells[ColumnIndex].Inner));
      ReadCell(Cells[ColumnIndex], RowIndex, ColumnIndex, Table);
    end;
  end;
end;

procedure TPowerPointTableReader.ReadTableProperties(const TableXml: string);
begin
  FOptions := Default(TPowerPointTableOptions);
  FStyleXml := '';

  var Properties: TXmlElement;
  if not TXmlChildren.TryGet(TableXml, ElementTableProperties, Properties) then
    Exit;

  FOptions.FirstRow := TXml.BooleanOf(Properties.Attribute(AttributeFirstRow), False);
  FOptions.LastRow := TXml.BooleanOf(Properties.Attribute(AttributeLastRow), False);
  FOptions.FirstColumn := TXml.BooleanOf(Properties.Attribute(AttributeFirstColumn), False);
  FOptions.LastColumn := TXml.BooleanOf(Properties.Attribute(AttributeLastColumn), False);
  FOptions.BandRows := TXml.BooleanOf(Properties.Attribute(AttributeBandRow), False);
  FOptions.BandColumns := TXml.BooleanOf(Properties.Attribute(AttributeBandColumn), False);

  var StyleId: TXmlElement;
  if not TXmlChildren.TryGet(Properties.Inner, ElementTableStyleId, StyleId) then
    Exit;

  const Id = StyleId.Inner.Trim;
  for var Style in TXml.FindElements(FTableStylesXml, ElementTableStyle) do
  begin
    if SameText(Style.Attribute(AttributeStyleId), Id) then
    begin
      FStyleXml := Style.Inner;
      Break;
    end;
  end;
end;

procedure TPowerPointTableReader.ReadGrid(const TableXml: string; const Table: TPowerPointTable);
begin
  var Grid: TXmlElement;
  if not TXmlChildren.TryGet(TableXml, ElementGrid, Grid) then
    Exit;

  const Columns = TXmlChildren.Named(Grid.Inner, ElementGridColumn);
  for var Index := 0 to High(Columns) do
  begin
    if Index < FColumnCount then
      Table.SetColumnWidth(Index, StrToInt64Def(Columns[Index].Attribute(AttributeWidth), 0));
  end;
end;

procedure TPowerPointTableReader.ReadCell(const CellElement: TXmlElement; const Row, Column: Integer; const Table: TPowerPointTable);
begin
  const Cell = TPowerPointTableCell.Create;
  Table.SetCell(Row, Column, Cell);

  const GridSpan = StrToIntDef(CellElement.Attribute(AttributeGridSpan), 1);
  const RowSpan = StrToIntDef(CellElement.Attribute(AttributeRowSpan), 1);
  Cell.SetSpans(GridSpan, RowSpan);
  Cell.SetMerged(TXml.BooleanOf(CellElement.Attribute(AttributeHorizontalMerge), False) or
                 TXml.BooleanOf(CellElement.Attribute(AttributeVerticalMerge), False));

  const Parts = StyleParts(Row, Column);

  var Properties: TXmlElement;
  const HasProperties = TXmlChildren.TryGet(CellElement.Inner, ElementCellProperties, Properties);
  Cell.SetFill(CellFill(Properties.Inner, HasProperties, Parts));
  for var Side := Low(TPowerPointBorderSide) to High(TPowerPointBorderSide) do
    Cell.SetBorder(Side, CellBorder(Properties.Inner, HasProperties, Parts, Row, Column, Side));
  if HasProperties then
    Cell.SetAnchor(Anchor(Properties.Attribute(AttributeAnchor)));

  const StyleLevel = TextLevel(Parts);
  var BaseLevels: TPowerPointLevelChain := FBaseLevels;
  var LevelChain: TPowerPointLevelChain :=
    function(const Level: Integer): TArray<TXmlElement>
    begin
      Result := [StyleLevel] + BaseLevels(Level);
    end;

  var TextBody: TXmlElement;
  if not TXmlChildren.TryGet(CellElement.Inner, ElementTextBody, TextBody) then
    Exit;

  for var Paragraph in TXmlChildren.Named(TextBody.Inner, ElementParagraph) do
    FParagraphs.Read(Paragraph.Inner, Cell.AddParagraph, LevelChain);
end;

// The parts of the table style that apply to a cell, the strongest first:
// first and last row win over first and last column, which win over the
// banding, which wins over the whole table.
function TPowerPointTableReader.StyleParts(const Row, Column: Integer): TArray<TPowerPointTableStylePart>;
begin
  Result := [];
  const LastRow = FRowCount - 1;
  const LastColumn = FColumnCount - 1;
  const IsFirstRow = (FOptions.FirstRow and (Row = 0));
  const IsLastRow = (FOptions.LastRow and (Row = LastRow));
  const IsFirstColumn = (FOptions.FirstColumn and (Column = 0));
  const IsLastColumn = (FOptions.LastColumn and (Column = LastColumn));

  if IsFirstRow then
    Result := Result + StylePart(StyleFirstRow, 0, 0, 0, LastColumn);
  if IsLastRow then
    Result := Result + StylePart(StyleLastRow, LastRow, LastRow, 0, LastColumn);
  if IsFirstColumn then
    Result := Result + StylePart(StyleFirstColumn, 0, LastRow, 0, 0);
  if IsLastColumn then
    Result := Result + StylePart(StyleLastColumn, 0, LastRow, LastColumn, LastColumn);

  var BandRow := Row;
  if FOptions.FirstRow then
    Dec(BandRow);
  var BandColumn := Column;
  if FOptions.FirstColumn then
    Dec(BandColumn);

  const IsBandedRow = (FOptions.BandRows and not (IsFirstRow or IsLastRow) and (BandRow >= 0));
  if IsBandedRow then
  begin
    if Odd(BandRow) then
      Result := Result + StylePart(StyleBand2Horizontal, Row, Row, 0, LastColumn)
    else
      Result := Result + StylePart(StyleBand1Horizontal, Row, Row, 0, LastColumn);
  end;

  const IsBandedColumn = (FOptions.BandColumns and not (IsFirstColumn or IsLastColumn) and (BandColumn >= 0));
  if IsBandedColumn then
  begin
    if Odd(BandColumn) then
      Result := Result + StylePart(StyleBand2Vertical, 0, LastRow, Column, Column)
    else
      Result := Result + StylePart(StyleBand1Vertical, 0, LastRow, Column, Column);
  end;

  Result := Result + StylePart(StyleWholeTable, 0, LastRow, 0, LastColumn);
end;

// The style part Name covering the given rows and columns, or nothing when
// the table style does not define that part.
function TPowerPointTableReader.StylePart(const Name: string;
                                          const FirstRow, LastRow, FirstColumn, LastColumn: Integer): TArray<TPowerPointTableStylePart>;
begin
  Result := [];
  var Part: TPowerPointTableStylePart;
  if not TXmlChildren.TryGet(FStyleXml, Name, Part.Element) then
    Exit;

  Part.FirstRow := FirstRow;
  Part.LastRow := LastRow;
  Part.FirstColumn := FirstColumn;
  Part.LastColumn := LastColumn;
  Result := [Part];
end;

function TPowerPointTableReader.CellFill(const CellProperties: string; const HasProperties: Boolean;
                                         const Parts: TArray<TPowerPointTableStylePart>): TPowerPointFill;
begin
  if HasProperties and FFills.TryReadFill(CellProperties, FPart, Result) then
    Exit;

  for var Part in Parts do
  begin
    var Fill: TXmlElement;
    if TXmlChildren.TryGetPath(Part.Element.Inner, [ElementCellStyle, ElementStyleFill], Fill) then
    begin
      if FFills.TryReadFill(Fill.Inner, FPart, Result) then
        Exit;
    end;

    var Reference: TXmlElement;
    if TXmlChildren.TryGetPath(Part.Element.Inner, [ElementCellStyle, ElementStyleFillReference], Reference) then
    begin
      if FFills.TryReadFillReference(Reference, Result) then
        Exit;
    end;
  end;

  Result := TPowerPointFill.None;
end;

// A side the cell states itself (a:lnL, a:lnT, ...) wins; otherwise the
// strongest style part that draws that side does.
function TPowerPointTableReader.CellBorder(const CellProperties: string; const HasProperties: Boolean;
                                           const Parts: TArray<TPowerPointTableStylePart>; const Row, Column: Integer;
                                           const Side: TPowerPointBorderSide): TPowerPointLine;
begin
  var Border: TXmlElement;
  const CellSide = CellBorderNames[Side];
  if HasProperties and TXmlChildren.TryGet(CellProperties, CellSide, Border) then
  begin
    const AttributesAndClose = Border.OpenTag.Substring(Length(CellSide) + 1);
    const Attributes = AttributesAndClose.TrimRight(['>', '/']);
    const SideXml = Format('<a:ln%s>%s</a:ln>', [Attributes, Border.Inner]);
    if FFills.TryReadLine(SideXml, Result) then
      Exit;
  end;

  for var Part in Parts do
  begin
    var Borders: TXmlElement;
    if not TXmlChildren.TryGetPath(Part.Element.Inner, [ElementCellStyle, ElementCellBorders], Borders) then
      Continue;

    const StyleSide = StyleBorderName(Part, Row, Column, Side);
    if TXmlChildren.TryGet(Borders.Inner, StyleSide, Border) and FFills.TryReadLine(Border.Inner, Result) then
      Exit;
  end;

  Result := TPowerPointLine.None;
end;

class function TPowerPointTableReader.StyleBorderName(const Part: TPowerPointTableStylePart; const Row, Column: Integer;
                                                      const Side: TPowerPointBorderSide): string;
begin
  case Side of
    TPowerPointBorderSide.Left   : Result := IfThen(Column = Part.FirstColumn, StyleBorderLeft, StyleBorderInsideVertical);
    TPowerPointBorderSide.Right  : Result := IfThen(Column = Part.LastColumn, StyleBorderRight, StyleBorderInsideVertical);
    TPowerPointBorderSide.Top    : Result := IfThen(Row = Part.FirstRow, StyleBorderTop, StyleBorderInsideHorizontal);
    TPowerPointBorderSide.Bottom : Result := IfThen(Row = Part.LastRow, StyleBorderBottom, StyleBorderInsideHorizontal);
  else
    raise ENotSupportedException.CreateFmt('Unsupported border side: %d', [Ord(Side)]);
  end;
end;

// The text formatting the table style gives a cell, as a level element that
// goes in front of the levels table text otherwise starts from.
function TPowerPointTableReader.TextLevel(const Parts: TArray<TPowerPointTableStylePart>): TXmlElement;
begin
  var Attributes := '';
  var ColorXml := '';

  for var Part in Parts do
  begin
    var TextStyle: TXmlElement;
    if not TXmlChildren.TryGet(Part.Element.Inner, ElementCellTextStyle, TextStyle) then
      Continue;

    if Attributes.IsEmpty then
    begin
      const IsBold = (TextStyle.Attribute(AttributeBold) = StyleOn);
      const IsItalic = (TextStyle.Attribute(AttributeItalic) = StyleOn);
      if IsBold then
        Attributes := Attributes + Format(AttributeFormat, [AttributeBold, '1']);
      if IsItalic then
        Attributes := Attributes + Format(AttributeFormat, [AttributeItalic, '1']);
    end;

    if ColorXml.IsEmpty then
    begin
      for var Child in TXmlChildren.All(TextStyle.Inner) do
      begin
        if TXmlChildren.NameOf(Child) <> ElementFontReference then
        begin
          ColorXml := RawXml(Child);
          Break;
        end;

        const ReferenceColors = TXmlChildren.All(Child.Inner);
        if Length(ReferenceColors) > 0 then
          ColorXml := RawXml(ReferenceColors[0]);
      end;
    end;
  end;

  var ColorFill := '';
  if not ColorXml.IsEmpty then
    ColorFill := Format(SolidFillFormat, [ColorXml]);

  Result.StartPos := 0;
  Result.EndPos := 0;
  Result.OpenTag := TextLevelOpenTag;
  Result.Inner := Format(DefaultRunPropertiesFormat, [Attributes, ColorFill]);
end;

class function TPowerPointTableReader.CellText(const CellXml: string): string;
begin
  var Lines := TList<string>.Create;
  try
    for var Paragraph in TXml.FindElements(CellXml, ElementParagraph) do
    begin
      const Line = TPowerPointParagraphReader.TextOf(Paragraph.Inner);
      if not Line.IsEmpty then
        Lines.Add(Line);
    end;

    Result := string.Join(sLineBreak, Lines.ToArray);
  finally
    Lines.Free;
  end;
end;

class function TPowerPointTableReader.Anchor(const Value: string): TPowerPointTextAnchor;
begin
  if Value = 'ctr' then
    Result := TPowerPointTextAnchor.Middle
  else if Value = 'b' then
    Result := TPowerPointTextAnchor.Bottom
  else
    Result := TPowerPointTextAnchor.Top;
end;

class function TPowerPointTableReader.RawXml(const Element: TXmlElement): string;
begin
  const IsSelfClosing = Element.OpenTag.EndsWith('/>');
  if IsSelfClosing then
    Exit(Element.OpenTag);

  Result := Format('%s%s</%s>', [Element.OpenTag, Element.Inner, TXmlChildren.NameOf(Element)]);
end;

end.
