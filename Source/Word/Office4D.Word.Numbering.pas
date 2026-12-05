unit Office4D.Word.Numbering;

interface

uses
  System.Generics.Collections,
  Office4D.Word;

type
  /// <summary>
  /// The list definitions of word/numbering.xml. A paragraph names a w:num
  /// (numId) and a level (ilvl); the w:num points at a w:abstractNum, whose
  /// w:lvl for that level states the number format. A w:lvlOverride on the
  /// w:num that brings its own w:lvl wins over the abstract definition.
  /// "bullet" makes a bulleted list, "none" no list marker at all, and every
  /// other format (decimal, lowerLetter, upperRoman, ...) a numbered list.
  /// </summary>
  TWordNumbering = class
  private
    FAbstractFormats: TDictionary<string, string>;
    FOverrideFormats: TDictionary<string, string>;
    FAbstractOfNum: TDictionary<Integer, string>;

    procedure ReadAbstractNum(const AbstractNum: string; const AbstractNumId: string);
    procedure ReadNum(const NumXml: string; const NumId: Integer);
    procedure ReadLevels(const Xml, KeyPrefix: string; const Formats: TDictionary<string, string>);
    function TryGetFormat(const NumId, ListLevel: Integer; out NumberFormat: string): Boolean;
    class function LevelKey(const Owner: string; const ListLevel: Integer): string; static;
    class function ListStyleOfFormat(const NumberFormat: string): TListStyle; static;
  public
    constructor Create;
    destructor Destroy; override;

    procedure LoadFromXml(const Xml: string);

    /// <summary>
    /// The kind of list a paragraph with this numId and ilvl is in. numId 0
    /// and a numId without definition are no list.
    /// </summary>
    function ListStyleOf(const NumId, ListLevel: Integer): TListStyle;
  end;

implementation

uses
  System.SysUtils,
  Office4D.Xml;

const
  ElementAbstractNum = 'w:abstractNum';
  ElementNum = 'w:num';
  ElementAbstractNumId = 'w:abstractNumId';
  ElementLevel = 'w:lvl';
  ElementLevelOverride = 'w:lvlOverride';
  ElementNumberFormat = 'w:numFmt';

  AttributeAbstractNumId = 'w:abstractNumId';
  AttributeNumId = 'w:numId';
  AttributeLevel = 'w:ilvl';
  AttributeVal = 'w:val';

  FormatBullet = 'bullet';
  FormatNone = 'none';
  NumIdNoList = 0;
  KeyFormat = '%s#%d';
  NumKeyFormat = 'num:%d';

{ TWordNumbering }

constructor TWordNumbering.Create;
begin
  inherited Create;
  FAbstractFormats := TDictionary<string, string>.Create;
  FOverrideFormats := TDictionary<string, string>.Create;
  FAbstractOfNum := TDictionary<Integer, string>.Create;
end;

destructor TWordNumbering.Destroy;
begin
  FAbstractOfNum.Free;
  FOverrideFormats.Free;
  FAbstractFormats.Free;
  inherited;
end;

procedure TWordNumbering.LoadFromXml(const Xml: string);
begin
  FAbstractFormats.Clear;
  FOverrideFormats.Clear;
  FAbstractOfNum.Clear;

  for var AbstractNum in TXml.FindElements(Xml, ElementAbstractNum) do
    ReadAbstractNum(AbstractNum.Inner, AbstractNum.Attribute(AttributeAbstractNumId));

  for var Num in TXml.FindElements(Xml, ElementNum) do
  begin
    const NumId = StrToIntDef(Num.Attribute(AttributeNumId), NumIdNoList);
    const IsList = (NumId <> NumIdNoList);
    if IsList then
      ReadNum(Num.Inner, NumId);
  end;
end;

procedure TWordNumbering.ReadAbstractNum(const AbstractNum: string; const AbstractNumId: string);
begin
  ReadLevels(AbstractNum, AbstractNumId, FAbstractFormats);
end;

procedure TWordNumbering.ReadNum(const NumXml: string; const NumId: Integer);
begin
  var AbstractNumIdElement: TXmlElement;
  if TXml.TryFindElement(NumXml, ElementAbstractNumId, AbstractNumIdElement) then
    FAbstractOfNum.AddOrSetValue(NumId, AbstractNumIdElement.Attribute(AttributeVal));

  for var LevelOverride in TXml.FindElements(NumXml, ElementLevelOverride) do
    ReadLevels(LevelOverride.Inner, Format(NumKeyFormat, [NumId]), FOverrideFormats);
end;

procedure TWordNumbering.ReadLevels(const Xml, KeyPrefix: string; const Formats: TDictionary<string, string>);
begin
  for var Level in TXml.FindElements(Xml, ElementLevel) do
  begin
    var NumberFormat: TXmlElement;
    if not TXml.TryFindElement(Level.Inner, ElementNumberFormat, NumberFormat) then
      Continue;

    const ListLevel = StrToIntDef(Level.Attribute(AttributeLevel), 0);
    Formats.AddOrSetValue(LevelKey(KeyPrefix, ListLevel), NumberFormat.Attribute(AttributeVal));
  end;
end;

function TWordNumbering.ListStyleOf(const NumId, ListLevel: Integer): TListStyle;
begin
  var NumberFormat: string;
  if not TryGetFormat(NumId, ListLevel, NumberFormat) then
    Exit(TListStyle.None);

  Result := ListStyleOfFormat(NumberFormat);
end;

function TWordNumbering.TryGetFormat(const NumId, ListLevel: Integer; out NumberFormat: string): Boolean;
begin
  if FOverrideFormats.TryGetValue(LevelKey(Format(NumKeyFormat, [NumId]), ListLevel), NumberFormat) then
    Exit(True);

  var AbstractNumId: string;
  if not FAbstractOfNum.TryGetValue(NumId, AbstractNumId) then
    Exit(False);

  Result := FAbstractFormats.TryGetValue(LevelKey(AbstractNumId, ListLevel), NumberFormat);
end;

class function TWordNumbering.LevelKey(const Owner: string; const ListLevel: Integer): string;
begin
  Result := Format(KeyFormat, [Owner, ListLevel]);
end;

class function TWordNumbering.ListStyleOfFormat(const NumberFormat: string): TListStyle;
begin
  const IsBullet = (NumberFormat = FormatBullet);
  if IsBullet then
    Exit(TListStyle.Bullet);

  const HasNoMarker = (NumberFormat = FormatNone);
  if HasNoMarker then
    Exit(TListStyle.None);

  Result := TListStyle.Numbered;
end;

end.
