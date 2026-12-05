unit Office4D.PowerPoint.Paragraphs;

interface

uses
  Office4D.Xml,
  Office4D.PowerPoint,
  Office4D.PowerPoint.TextStyles;

type
  /// <summary>
  /// Gives the level elements (a:lvlNpPr) a paragraph of Level inherits
  /// from, most specific first.
  /// </summary>
  TPowerPointLevelChain = reference to function(const Level: Integer): TArray<TXmlElement>;

  /// <summary>
  /// Reads DrawingML paragraphs (a:p): their runs, fields and line breaks in
  /// order, what each run states itself, and, given a level chain, the
  /// paragraph format and run styles they are shown with.
  /// </summary>
  TPowerPointParagraphReader = class
  private
    FTextStyles: TPowerPointTextStyleResolver;

    procedure ReadRuns(const ParagraphXml: string; const Paragraph: IPowerPointParagraph;
                       const Levels: TArray<TXmlElement>; const IsStyled: Boolean);
    procedure ApplyRunProperties(const Run: IPowerPointRun; const RunProperties: TXmlElement);
    function RunChain(const RunProperties: TXmlElement; const HasRunProperties: Boolean;
                      const Levels: TArray<TXmlElement>): TArray<TXmlElement>;
    class function LineBreakText: string; static;
  public
    /// <summary>
    /// TextStyles may be nil when only the text and the run's own
    /// properties are wanted. It stays owned by the caller.
    /// </summary>
    constructor Create(const TextStyles: TPowerPointTextStyleResolver);

    /// <summary>
    /// Reads the paragraph whose content is ParagraphXml into Paragraph:
    /// bullet, level, runs and their own properties.
    /// </summary>
    procedure Read(const ParagraphXml: string; const Paragraph: IPowerPointParagraph); overload;

    /// <summary>
    /// As Read, and resolves the paragraph format and run styles through the
    /// levels LevelChain gives for the paragraph's level.
    /// </summary>
    procedure Read(const ParagraphXml: string; const Paragraph: IPowerPointParagraph;
                   const LevelChain: TPowerPointLevelChain); overload;

    /// <summary>
    /// The text of every a:t in Xml, a:br as a line break.
    /// </summary>
    class function TextOf(const Xml: string): string; static;
  end;

implementation

uses
  System.SysUtils,
  Office4D.PowerPoint.Model,
  Office4D.PowerPoint.XmlChildren;

const
  ElementParagraphProperties = 'a:pPr';
  ElementRun = 'a:r';
  ElementField = 'a:fld';
  ElementLineBreak = 'a:br';
  ElementRunProperties = 'a:rPr';
  ElementEndParagraphProperties = 'a:endParaRPr';
  ElementDefaultRunProperties = 'a:defRPr';
  ElementText = 'a:t';
  ElementSolidFill = 'a:solidFill';
  ElementRgbColor = 'a:srgbClr';
  ElementLatinFont = 'a:latin';
  ElementBulletChar = 'a:buChar';
  ElementBulletAutoNumber = 'a:buAutoNum';
  LineBreakRunXml = '<a:r><a:t>' + sLineBreak + '</a:t></a:r>';

  AttributeLevel = 'lvl';
  AttributeSize = 'sz';
  AttributeBold = 'b';
  AttributeItalic = 'i';
  AttributeUnderline = 'u';
  AttributeValue = 'val';
  AttributeTypeface = 'typeface';

  UnderlineSingle = 'sng';
  HundredthsPerPoint = 100;

{ TPowerPointParagraphReader }

constructor TPowerPointParagraphReader.Create(const TextStyles: TPowerPointTextStyleResolver);
begin
  inherited Create;
  FTextStyles := TextStyles;
end;

procedure TPowerPointParagraphReader.Read(const ParagraphXml: string; const Paragraph: IPowerPointParagraph);
begin
  Read(ParagraphXml, Paragraph, nil);
end;

procedure TPowerPointParagraphReader.Read(const ParagraphXml: string; const Paragraph: IPowerPointParagraph;
                                          const LevelChain: TPowerPointLevelChain);
begin
  var Properties: TXmlElement;
  const HasProperties = TXmlChildren.TryGet(ParagraphXml, ElementParagraphProperties, Properties);

  var OwnBullet: TXmlElement;
  const HasOwnBullet = (HasProperties and
                        (TXmlChildren.TryGet(Properties.Inner, ElementBulletChar, OwnBullet) or
                         TXmlChildren.TryGet(Properties.Inner, ElementBulletAutoNumber, OwnBullet)));
  Paragraph.Bullet := HasOwnBullet;
  if HasProperties then
    Paragraph.IndentLevel := StrToIntDef(Properties.Attribute(AttributeLevel), 0);

  const IsStyled = (Assigned(FTextStyles) and Assigned(LevelChain));
  var Levels: TArray<TXmlElement> := [];
  if IsStyled then
    Levels := LevelChain(Paragraph.IndentLevel);

  ReadRuns(ParagraphXml, Paragraph, Levels, IsStyled);
  if not IsStyled then
    Exit;

  var EndProperties: TXmlElement;
  const HasEndProperties = TXmlChildren.TryGet(ParagraphXml, ElementEndParagraphProperties, EndProperties);
  const LevelStyle = FTextStyles.ResolveRun(RunChain(EndProperties, HasEndProperties, Levels));

  var ParagraphChain: TArray<TXmlElement> := [];
  if HasProperties then
    ParagraphChain := [Properties];
  ParagraphChain := ParagraphChain + Levels;

  const Format = FTextStyles.ResolveParagraph(ParagraphChain, LevelStyle);
  (Paragraph as TPowerPointParagraph).SetFormat(Format);
end;

procedure TPowerPointParagraphReader.ReadRuns(const ParagraphXml: string; const Paragraph: IPowerPointParagraph;
                                              const Levels: TArray<TXmlElement>; const IsStyled: Boolean);
begin
  for var Child in TXmlChildren.All(ParagraphXml) do
  begin
    const Name = TXmlChildren.NameOf(Child);
    const IsTextRun = ((Name = ElementRun) or (Name = ElementField));
    const IsLineBreak = (Name = ElementLineBreak);
    if not (IsTextRun or IsLineBreak) then
      Continue;

    var Text := '';
    var TextElement: TXmlElement;
    if IsLineBreak then
      Text := LineBreakText
    else if TXmlChildren.TryGet(Child.Inner, ElementText, TextElement) then
      Text := TXml.Unescape(TextElement.Inner)
    else
      Continue;

    const Run = Paragraph.AddRun(Text);

    var RunProperties: TXmlElement;
    const HasRunProperties = TXmlChildren.TryGet(Child.Inner, ElementRunProperties, RunProperties);
    if HasRunProperties then
      ApplyRunProperties(Run, RunProperties);

    if IsStyled then
      (Run as TPowerPointRun).SetStyle(FTextStyles.ResolveRun(RunChain(RunProperties, HasRunProperties, Levels)));
  end;
end;

function TPowerPointParagraphReader.RunChain(const RunProperties: TXmlElement; const HasRunProperties: Boolean;
                                             const Levels: TArray<TXmlElement>): TArray<TXmlElement>;
begin
  Result := [];
  if HasRunProperties then
    Result := [RunProperties];

  for var Level in Levels do
  begin
    var Defaults: TXmlElement;
    if TXmlChildren.TryGet(Level.Inner, ElementDefaultRunProperties, Defaults) then
      Result := Result + [Defaults];
  end;
end;

procedure TPowerPointParagraphReader.ApplyRunProperties(const Run: IPowerPointRun; const RunProperties: TXmlElement);
begin
  Run.Bold := TXml.BooleanOf(RunProperties.Attribute(AttributeBold), False);
  Run.Italic := TXml.BooleanOf(RunProperties.Attribute(AttributeItalic), False);
  Run.Underline := (RunProperties.Attribute(AttributeUnderline) = UnderlineSingle);

  var Size: string;
  if TXml.TryGetAttribute(RunProperties.OpenTag, AttributeSize, Size) then
    Run.FontSize := StrToIntDef(Size, 0) div HundredthsPerPoint;

  // An outline (a:ln) carries a solidFill of its own, which is not the text colour.
  var Fill: TXmlElement;
  var Color: TXmlElement;
  const HasRgbColor = (TXmlChildren.TryGet(RunProperties.Inner, ElementSolidFill, Fill) and
                       TXmlChildren.TryGet(Fill.Inner, ElementRgbColor, Color));
  if HasRgbColor then
    Run.FontColor := Color.Attribute(AttributeValue);

  var LatinFont: TXmlElement;
  if TXmlChildren.TryGet(RunProperties.Inner, ElementLatinFont, LatinFont) then
    Run.FontName := LatinFont.Attribute(AttributeTypeface);
end;

class function TPowerPointParagraphReader.TextOf(const Xml: string): string;
begin
  const LineBreaks = TXml.FindElements(Xml, ElementLineBreak);
  const TextXml = TXml.ReplaceElements(Xml, LineBreaks,
    function(LineBreak: TXmlElement): string
    begin
      Result := LineBreakRunXml;
    end);

  Result := '';
  for var TextElement in TXml.FindElements(TextXml, ElementText) do
    Result := Result + TXml.Unescape(TextElement.Inner);
end;

class function TPowerPointParagraphReader.LineBreakText: string;
begin
  Result := sLineBreak;
end;

end.
