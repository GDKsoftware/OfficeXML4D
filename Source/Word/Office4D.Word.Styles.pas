unit Office4D.Word.Styles;

interface

uses
  System.Generics.Collections;

type
  /// <summary>
  /// What one w:style of type paragraph states itself, before its basedOn
  /// chain is followed. An unset OutlineLevel is OutlineLevelNotSet, because
  /// -1 is a stated level (body text); unset numbering values are -1.
  /// </summary>
  TWordParagraphStyle = record
  public
    StyleId: string;
    Name: string;
    BasedOn: string;
    OutlineLevel: Integer;
    NumId: Integer;
    ListLevel: Integer;
  end;

  /// <summary>
  /// The paragraph styles of word/styles.xml, with the questions a reader
  /// asks about a paragraph that names one: its outline level and the list
  /// it belongs to. Both follow the basedOn chain, the way Word does.
  ///
  /// Style ids are localized: a Dutch Word writes Kop1 where an English one
  /// writes Heading1. The w:name of a built-in style stays English in every
  /// language ("heading 1"), so a heading is recognised by its name when the
  /// chain states no w:outlineLvl, and by an id such as Heading1 when the
  /// document has no styles part at all.
  /// </summary>
  TWordStyleSheet = class
  public const
    OutlineLevelNotSet = -2;
  private
    FStyles: TDictionary<string, TWordParagraphStyle>;
    FDefaultStyleId: string;

    procedure ReadStyle(const StyleXml, OpenTag: string);
    function TryGetStyle(const StyleId: string; out Style: TWordParagraphStyle): Boolean;
    function BuiltInHeadingLevel(const Style: TWordParagraphStyle): Integer;
    class function HeadingLevelOf(const Value, Prefix: string): Integer; static;
  public
    constructor Create;
    destructor Destroy; override;

    procedure LoadFromXml(const Xml: string);

    /// <summary>
    /// The style a paragraph without w:pStyle has: the w:default paragraph
    /// style, empty when there is none.
    /// </summary>
    function EffectiveStyleId(const StyleId: string): string;

    /// <summary>
    /// 0 for a level 1 heading, 1 for level 2 and so on, -1 for body text.
    /// </summary>
    function OutlineLevelOf(const StyleId: string): Integer;

    /// <summary>
    /// Returns True with the numbering a style puts on its paragraphs, as
    /// list styles such as List Bullet do through their own w:numPr.
    /// </summary>
    function TryGetNumbering(const StyleId: string; out NumId, ListLevel: Integer): Boolean;

    /// <summary>
    /// Reads a w:outlineLvl value: 0 to 8 are heading levels, 9 and anything
    /// else is body text (-1).
    /// </summary>
    class function OutlineLevelFromValue(const Value: string): Integer; static;
  end;

implementation

uses
  System.SysUtils,
  Office4D.Xml;

const
  ElementStyle = 'w:style';
  ElementName = 'w:name';
  ElementBasedOn = 'w:basedOn';
  ElementParagraphProperties = 'w:pPr';
  ElementOutlineLevel = 'w:outlineLvl';
  ElementNumberingProperties = 'w:numPr';
  ElementNumId = 'w:numId';
  ElementListLevel = 'w:ilvl';

  AttributeType = 'w:type';
  AttributeStyleId = 'w:styleId';
  AttributeDefault = 'w:default';
  AttributeVal = 'w:val';

  StyleTypeParagraph = 'paragraph';
  BuiltInHeadingNamePrefix = 'heading ';
  BuiltInHeadingIdPrefix = 'Heading';

  NotSet = -1;
  BodyText = -1;
  LowestOutlineLevel = 8;
  HighestHeadingNumber = 9;

  /// A broken document can let styles name each other as basedOn; the chain
  /// is never followed further than this.
  MaxChainLength = 32;

{ TWordStyleSheet }

constructor TWordStyleSheet.Create;
begin
  inherited Create;
  FStyles := TDictionary<string, TWordParagraphStyle>.Create;
end;

destructor TWordStyleSheet.Destroy;
begin
  FStyles.Free;
  inherited;
end;

procedure TWordStyleSheet.LoadFromXml(const Xml: string);
begin
  FStyles.Clear;
  FDefaultStyleId := '';

  for var Element in TXml.FindElements(Xml, ElementStyle) do
  begin
    const IsParagraphStyle = (Element.Attribute(AttributeType) = StyleTypeParagraph);
    if IsParagraphStyle then
      ReadStyle(Element.Inner, Element.OpenTag);
  end;
end;

procedure TWordStyleSheet.ReadStyle(const StyleXml, OpenTag: string);
begin
  var Style: TWordParagraphStyle;
  Style.StyleId := TXml.AttributeValue(OpenTag, AttributeStyleId);
  Style.OutlineLevel := OutlineLevelNotSet;
  Style.NumId := NotSet;
  Style.ListLevel := NotSet;

  var Element: TXmlElement;
  if TXml.TryFindElement(StyleXml, ElementName, Element) then
    Style.Name := Element.Attribute(AttributeVal);
  if TXml.TryFindElement(StyleXml, ElementBasedOn, Element) then
    Style.BasedOn := Element.Attribute(AttributeVal);

  var ParagraphProperties: TXmlElement;
  if TXml.TryFindElement(StyleXml, ElementParagraphProperties, ParagraphProperties) then
  begin
    if TXml.TryFindElement(ParagraphProperties.Inner, ElementOutlineLevel, Element) then
      Style.OutlineLevel := OutlineLevelFromValue(Element.Attribute(AttributeVal));

    var Numbering: TXmlElement;
    if TXml.TryFindElement(ParagraphProperties.Inner, ElementNumberingProperties, Numbering) then
    begin
      if TXml.TryFindElement(Numbering.Inner, ElementNumId, Element) then
        Style.NumId := StrToIntDef(Element.Attribute(AttributeVal), NotSet);
      if TXml.TryFindElement(Numbering.Inner, ElementListLevel, Element) then
        Style.ListLevel := StrToIntDef(Element.Attribute(AttributeVal), NotSet);
    end;
  end;

  const IsDefault = TXml.BooleanOf(TXml.AttributeValue(OpenTag, AttributeDefault), False);
  if IsDefault and FDefaultStyleId.IsEmpty then
    FDefaultStyleId := Style.StyleId;

  FStyles.AddOrSetValue(Style.StyleId, Style);
end;

function TWordStyleSheet.EffectiveStyleId(const StyleId: string): string;
begin
  if StyleId.IsEmpty then
    Exit(FDefaultStyleId);

  Result := StyleId;
end;

function TWordStyleSheet.TryGetStyle(const StyleId: string; out Style: TWordParagraphStyle): Boolean;
begin
  Result := (not StyleId.IsEmpty) and FStyles.TryGetValue(StyleId, Style);
end;

function TWordStyleSheet.OutlineLevelOf(const StyleId: string): Integer;
begin
  var Style: TWordParagraphStyle;
  if not TryGetStyle(StyleId, Style) then
  begin
    const IdLevel = HeadingLevelOf(StyleId, BuiltInHeadingIdPrefix);
    Exit(IdLevel);
  end;

  for var Step := 1 to MaxChainLength do
  begin
    const HasOutlineLevel = (Style.OutlineLevel <> OutlineLevelNotSet);
    if HasOutlineLevel then
      Exit(Style.OutlineLevel);

    const HeadingLevel = BuiltInHeadingLevel(Style);
    const IsBuiltInHeading = (HeadingLevel <> BodyText);
    if IsBuiltInHeading then
      Exit(HeadingLevel);

    const BasedOn = Style.BasedOn;
    if not TryGetStyle(BasedOn, Style) then
      Break;
  end;

  Result := BodyText;
end;

function TWordStyleSheet.TryGetNumbering(const StyleId: string; out NumId, ListLevel: Integer): Boolean;
begin
  NumId := NotSet;
  ListLevel := 0;

  var Style: TWordParagraphStyle;
  if not TryGetStyle(StyleId, Style) then
    Exit(False);

  for var Step := 1 to MaxChainLength do
  begin
    const HasNumbering = (Style.NumId <> NotSet);
    if HasNumbering then
    begin
      NumId := Style.NumId;
      const HasListLevel = (Style.ListLevel <> NotSet);
      if HasListLevel then
        ListLevel := Style.ListLevel;
      Exit(True);
    end;

    const BasedOn = Style.BasedOn;
    if not TryGetStyle(BasedOn, Style) then
      Break;
  end;

  Result := False;
end;

function TWordStyleSheet.BuiltInHeadingLevel(const Style: TWordParagraphStyle): Integer;
begin
  Result := HeadingLevelOf(Style.Name.ToLower, BuiltInHeadingNamePrefix);
end;

class function TWordStyleSheet.HeadingLevelOf(const Value, Prefix: string): Integer;
begin
  if not Value.StartsWith(Prefix) then
    Exit(BodyText);

  const Number = StrToIntDef(Value.Substring(Prefix.Length), 0);
  const IsHeadingNumber = ((Number >= 1) and (Number <= HighestHeadingNumber));
  if not IsHeadingNumber then
    Exit(BodyText);

  Result := Number - 1;
end;

class function TWordStyleSheet.OutlineLevelFromValue(const Value: string): Integer;
begin
  const Level = StrToIntDef(Value, BodyText);
  const IsHeadingLevel = ((Level >= 0) and (Level <= LowestOutlineLevel));
  if not IsHeadingLevel then
    Exit(BodyText);

  Result := Level;
end;

end.
