unit Office4D.PowerPoint.TextStyles;

interface

uses
  Office4D.Xml,
  Office4D.PowerPoint,
  Office4D.PowerPoint.Colors;

type
  /// <summary>
  /// Resolves paragraph and run formatting through an inheritance chain.
  /// A chain lists property elements from the most specific to the least:
  /// for a paragraph its own a:pPr followed by the level elements
  /// (a:lvlNpPr) of the shape's list style, the layout and master
  /// placeholders and the master text styles; for a run its own a:rPr
  /// followed by the a:defRPr of those levels. Each property comes from the
  /// first element in the chain that states it.
  /// </summary>
  TPowerPointTextStyleResolver = class
  private
    FColors: TPowerPointColorResolver;
    FDefaultStyle: TPowerPointTextStyle;

    class function TryAttribute(const Chain: TArray<TXmlElement>; const Name: string; out Value: string): Boolean; static;
    class function TryChild(const Chain: TArray<TXmlElement>; const Names: array of string; out Child: TXmlElement): Boolean; static;
    class function SpacingPoints(const Spacing: TXmlElement; const FontSize: Double): Double; static;
    class function Alignment(const Value: string): TPowerPointTextAlignment; static;
    class function BulletFor(const Character, Typeface: string): string; static;
    procedure ResolveBullet(const Chain: TArray<TXmlElement>; var Format: TPowerPointParagraphFormat);
    function TryTextColor(const Chain: TArray<TXmlElement>; out Color: string): Boolean;
  public
    /// <summary>
    /// Colors stays owned by the caller. Text that states no colour at all
    /// gets tx1 through the colour map.
    /// </summary>
    constructor Create(const Colors: TPowerPointColorResolver);

    /// <summary>
    /// The a:lvlNpPr element names for Level 0 to 8.
    /// </summary>
    class function LevelElementName(const Level: Integer): string; static;

    function ResolveRun(const Chain: TArray<TXmlElement>): TPowerPointTextStyle;
    function ResolveParagraph(const Chain: TArray<TXmlElement>; const TextStyle: TPowerPointTextStyle): TPowerPointParagraphFormat;
  end;

implementation

uses
  System.SysUtils,
  System.Math,
  Office4D.PowerPoint.Css,
  Office4D.PowerPoint.XmlChildren;

const
  ElementSolidFill = 'a:solidFill';
  ElementGradientFill = 'a:gradFill';
  ElementNoFill = 'a:noFill';
  ElementGradientStops = 'a:gsLst';
  ElementGradientStop = 'a:gs';
  ElementLatin = 'a:latin';
  ElementBulletNone = 'a:buNone';
  ElementBulletChar = 'a:buChar';
  ElementBulletAutoNumber = 'a:buAutoNum';
  ElementBulletPicture = 'a:buBlip';
  ElementBulletFont = 'a:buFont';
  ElementBulletFontFollowsText = 'a:buFontTx';
  ElementBulletColor = 'a:buClr';
  ElementBulletColorFollowsText = 'a:buClrTx';
  ElementBulletSizePercent = 'a:buSzPct';
  ElementBulletSizePoints = 'a:buSzPts';
  ElementBulletSizeFollowsText = 'a:buSzTx';
  ElementLineSpacing = 'a:lnSpc';
  ElementSpaceBefore = 'a:spcBef';
  ElementSpaceAfter = 'a:spcAft';
  ElementSpacingPercent = 'a:spcPct';
  ElementSpacingPoints = 'a:spcPts';

  AttributeSize = 'sz';
  AttributeBold = 'b';
  AttributeItalic = 'i';
  AttributeUnderline = 'u';
  AttributeCapitals = 'cap';
  AttributeTypeface = 'typeface';
  AttributeAlignment = 'algn';
  AttributeMarginLeft = 'marL';
  AttributeIndent = 'indent';
  AttributeChar = 'char';
  AttributeType = 'type';
  AttributeStartAt = 'startAt';
  AttributeValue = 'val';

  UnderlineNone = 'none';
  CapitalsAll = 'all';
  CapitalsSmall = 'small';
  SchemeTextColorXml = '<a:schemeClr val="tx1"/>';
  LevelElementFormat = 'a:lvl%dpPr';
  DefaultBullet = #$2022;
  DefaultAutoNumberScheme = 'arabicPeriod';

  HundredthsPerPoint = 100;
  PercentScale = 100000;
  MaxLevel = 8;

  /// Symbol fonts put their glyphs on ordinary character codes; a browser
  /// without the font shows the letter. These are the bullets PowerPoint's
  /// bullet gallery and the Office themes use, as Unicode.
  SymbolBullets: array[0..10, 0..2] of string = (
    ('Wingdings', #$A7, #$25AA), ('Wingdings', 'q', #$2751), ('Wingdings', 'v', #$2756),
    ('Wingdings', #$D8, #$27A2), ('Wingdings', #$FC, #$2714), ('Wingdings', 'n', #$25A0),
    ('Wingdings', 'l', #$25CF), ('Wingdings 3', 'u', #$25B6), ('Wingdings 3', '}', #$25B6),
    ('Wingdings 3', #$C6, #$25B6), ('Symbol', #$B7, #$2022));
  SymbolAreaStart = $F000;
  SymbolAreaEnd = $F0FF;
  SymbolFontPrefixes: array[0..1] of string = ('Wingdings', 'Symbol');

{ TPowerPointTextStyleResolver }

constructor TPowerPointTextStyleResolver.Create(const Colors: TPowerPointColorResolver);
begin
  inherited Create;
  FColors := Colors;
  FDefaultStyle := TPowerPointTextStyle.Default;

  var TextColor: string;
  if FColors.TryResolve(SchemeTextColorXml, TextColor) then
    FDefaultStyle.Color := TextColor;
end;

class function TPowerPointTextStyleResolver.LevelElementName(const Level: Integer): string;
begin
  Result := Format(LevelElementFormat, [EnsureRange(Level, 0, MaxLevel) + 1]);
end;

function TPowerPointTextStyleResolver.ResolveRun(const Chain: TArray<TXmlElement>): TPowerPointTextStyle;
begin
  Result := FDefaultStyle;

  var Value: string;
  if TryAttribute(Chain, AttributeSize, Value) then
    Result.FontSize := StrToIntDef(Value, Round(Result.FontSize * HundredthsPerPoint)) / HundredthsPerPoint;
  if TryAttribute(Chain, AttributeBold, Value) then
    Result.Bold := TXml.BooleanOf(Value, False);
  if TryAttribute(Chain, AttributeItalic, Value) then
    Result.Italic := TXml.BooleanOf(Value, False);
  if TryAttribute(Chain, AttributeUnderline, Value) then
    Result.Underline := ((not Value.IsEmpty) and (Value <> UnderlineNone));
  if TryAttribute(Chain, AttributeCapitals, Value) then
  begin
    if Value = CapitalsAll then
      Result.Capitals := TPowerPointCapitals.All
    else if Value = CapitalsSmall then
      Result.Capitals := TPowerPointCapitals.Small
    else
      Result.Capitals := TPowerPointCapitals.None;
  end;

  var Color: string;
  if TryTextColor(Chain, Color) then
    Result.Color := Color;

  var Latin: TXmlElement;
  if TryChild(Chain, [ElementLatin], Latin) then
  begin
    const Typeface = Latin.Attribute(AttributeTypeface);
    if Assigned(FColors.Theme) then
      Result.FontName := FColors.Theme.ResolveTypeface(Typeface)
    else
      Result.FontName := Typeface;
  end
  else if Assigned(FColors.Theme) then
  begin
    Result.FontName := FColors.Theme.MinorFont;
  end;
end;

function TPowerPointTextStyleResolver.TryTextColor(const Chain: TArray<TXmlElement>; out Color: string): Boolean;
begin
  var Fill: TXmlElement;
  if not TryChild(Chain, [ElementSolidFill, ElementGradientFill, ElementNoFill], Fill) then
    Exit(False);

  const FillName = TXmlChildren.NameOf(Fill);
  if FillName = ElementSolidFill then
    Exit(FColors.TryResolve(Fill.Inner, Color));

  var Stops: TXmlElement;
  var FirstStop: TXmlElement;
  const HasStop = ((FillName = ElementGradientFill) and
                   TXmlChildren.TryGet(Fill.Inner, ElementGradientStops, Stops) and
                   TXmlChildren.TryGet(Stops.Inner, ElementGradientStop, FirstStop));
  if HasStop then
    Exit(FColors.TryResolve(FirstStop.Inner, Color));

  Result := False;
end;

function TPowerPointTextStyleResolver.ResolveParagraph(const Chain: TArray<TXmlElement>;
                                                       const TextStyle: TPowerPointTextStyle): TPowerPointParagraphFormat;
begin
  Result := TPowerPointParagraphFormat.Default;
  Result.TextStyle := TextStyle;

  var Value: string;
  if TryAttribute(Chain, AttributeAlignment, Value) then
    Result.Alignment := Alignment(Value);
  if TryAttribute(Chain, AttributeMarginLeft, Value) then
    Result.MarginLeft := StrToInt64Def(Value, 0);
  if TryAttribute(Chain, AttributeIndent, Value) then
    Result.Indent := StrToInt64Def(Value, 0);

  ResolveBullet(Chain, Result);

  var Spacing: TXmlElement;
  if TryChild(Chain, [ElementLineSpacing], Spacing) then
  begin
    var Percent: TXmlElement;
    var Points: TXmlElement;
    if TXmlChildren.TryGet(Spacing.Inner, ElementSpacingPercent, Percent) then
      Result.LineSpacing := StrToIntDef(Percent.Attribute(AttributeValue), PercentScale) / PercentScale
    else if TXmlChildren.TryGet(Spacing.Inner, ElementSpacingPoints, Points) then
      Result.LineSpacingPoints := StrToIntDef(Points.Attribute(AttributeValue), 0) / HundredthsPerPoint;
  end;

  if TryChild(Chain, [ElementSpaceBefore], Spacing) then
    Result.SpaceBefore := SpacingPoints(Spacing, TextStyle.FontSize);
  if TryChild(Chain, [ElementSpaceAfter], Spacing) then
    Result.SpaceAfter := SpacingPoints(Spacing, TextStyle.FontSize);
end;

procedure TPowerPointTextStyleResolver.ResolveBullet(const Chain: TArray<TXmlElement>; var Format: TPowerPointParagraphFormat);
begin
  var Bullet: TXmlElement;
  if not TryChild(Chain, [ElementBulletNone, ElementBulletChar, ElementBulletAutoNumber, ElementBulletPicture], Bullet) then
    Exit;

  const BulletName = TXmlChildren.NameOf(Bullet);
  if BulletName = ElementBulletNone then
    Exit;

  if BulletName = ElementBulletAutoNumber then
  begin
    Format.BulletKind := TPowerPointBulletKind.AutoNumber;
    Format.AutoNumberScheme := Bullet.Attribute(AttributeType);
    if Format.AutoNumberScheme.IsEmpty then
      Format.AutoNumberScheme := DefaultAutoNumberScheme;
    Format.AutoNumberStart := EnsureRange(StrToIntDef(Bullet.Attribute(AttributeStartAt), 1), 1, TPowerPointCss.MaxAutoNumber);
  end
  else
  begin
    var Typeface := '';
    var Font: TXmlElement;
    const HasOwnFont = (TryChild(Chain, [ElementBulletFont, ElementBulletFontFollowsText], Font) and
                        (TXmlChildren.NameOf(Font) = ElementBulletFont));
    if HasOwnFont then
      Typeface := Font.Attribute(AttributeTypeface);

    Format.BulletKind := TPowerPointBulletKind.Character;
    Format.BulletChar := BulletFor(Bullet.Attribute(AttributeChar), Typeface);
  end;

  var BulletColor: TXmlElement;
  const HasOwnColor = (TryChild(Chain, [ElementBulletColor, ElementBulletColorFollowsText], BulletColor) and
                       (TXmlChildren.NameOf(BulletColor) = ElementBulletColor));
  var Color: string;
  if HasOwnColor and FColors.TryResolve(BulletColor.Inner, Color) then
    Format.BulletColor := Color;

  var BulletSize: TXmlElement;
  if TryChild(Chain, [ElementBulletSizePercent, ElementBulletSizePoints, ElementBulletSizeFollowsText], BulletSize) then
  begin
    const SizeName = TXmlChildren.NameOf(BulletSize);
    const SizeValue = StrToIntDef(BulletSize.Attribute(AttributeValue), 0);
    const HasTextSize = (Format.TextStyle.FontSize > 0);
    if (SizeName = ElementBulletSizePercent) and (SizeValue > 0) then
      Format.BulletSize := SizeValue / PercentScale
    else if (SizeName = ElementBulletSizePoints) and (SizeValue > 0) and HasTextSize then
      Format.BulletSize := SizeValue / HundredthsPerPoint / Format.TextStyle.FontSize;
  end;
end;

// Symbol fonts are also addressed through the private use area: U+F075 is
// the 'u' of Wingdings 3.
class function TPowerPointTextStyleResolver.BulletFor(const Character, Typeface: string): string;
begin
  var SymbolCharacter := Character;
  const IsPrivateUse = ((Character.Length = 1) and (Ord(Character[1]) >= SymbolAreaStart) and (Ord(Character[1]) <= SymbolAreaEnd));
  if IsPrivateUse then
    SymbolCharacter := Char(Ord(Character[1]) - SymbolAreaStart);

  for var Index := Low(SymbolBullets) to High(SymbolBullets) do
  begin
    const IsKnown = (SameText(SymbolBullets[Index, 0], Typeface) and (SymbolBullets[Index, 1] = SymbolCharacter));
    if IsKnown then
      Exit(SymbolBullets[Index, 2]);
  end;

  for var Prefix in SymbolFontPrefixes do
  begin
    if Typeface.StartsWith(Prefix, True) then
      Exit(DefaultBullet);
  end;

  if Character.IsEmpty then
    Result := DefaultBullet
  else
    Result := Character;
end;

class function TPowerPointTextStyleResolver.SpacingPoints(const Spacing: TXmlElement; const FontSize: Double): Double;
begin
  var Amount: TXmlElement;
  if TXmlChildren.TryGet(Spacing.Inner, ElementSpacingPoints, Amount) then
    Exit(StrToIntDef(Amount.Attribute(AttributeValue), 0) / HundredthsPerPoint);

  if TXmlChildren.TryGet(Spacing.Inner, ElementSpacingPercent, Amount) then
    Exit(StrToIntDef(Amount.Attribute(AttributeValue), 0) / PercentScale * FontSize);

  Result := 0;
end;

class function TPowerPointTextStyleResolver.Alignment(const Value: string): TPowerPointTextAlignment;
begin
  if Value = 'ctr' then
    Result := TPowerPointTextAlignment.Center
  else if Value = 'r' then
    Result := TPowerPointTextAlignment.Right
  else if (Value = 'just') or (Value = 'dist') or (Value = 'justLow') or (Value = 'thaiDist') then
    Result := TPowerPointTextAlignment.Justify
  else
    Result := TPowerPointTextAlignment.Left;
end;

class function TPowerPointTextStyleResolver.TryAttribute(const Chain: TArray<TXmlElement>; const Name: string; out Value: string): Boolean;
begin
  for var Element in Chain do
  begin
    if TXml.TryGetAttribute(Element.OpenTag, Name, Value) then
      Exit(True);
  end;
  Result := False;
end;

class function TPowerPointTextStyleResolver.TryChild(const Chain: TArray<TXmlElement>; const Names: array of string;
                                                     out Child: TXmlElement): Boolean;
begin
  for var Element in Chain do
  begin
    for var Candidate in TXmlChildren.All(Element.Inner) do
    begin
      const CandidateName = TXmlChildren.NameOf(Candidate);
      for var Name in Names do
      begin
        if CandidateName = Name then
        begin
          Child := Candidate;
          Exit(True);
        end;
      end;
    end;
  end;
  Result := False;
end;

end.
