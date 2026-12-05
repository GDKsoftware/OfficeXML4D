unit Office4D.PowerPoint.Theme;

interface

uses
  System.Generics.Collections,
  Office4D.Xml,
  Office4D.PowerPoint.Parts;

type
  /// <summary>
  /// The parts of a theme (ppt/theme/themeN.xml) a slide is drawn with: the
  /// twelve scheme colours, the major (headings) and minor (body) fonts and
  /// the style matrix that p:style references and background references
  /// (p:bgRef) point into. Colours are kept as the colour elements the theme
  /// states, so the colour resolver applies transforms on top of them.
  /// </summary>
  TPowerPointTheme = class
  private
    FPart: TPowerPointPart;
    FColors: TDictionary<string, TXmlElement>;
    FMajorFont: string;
    FMinorFont: string;
    FFillStyles: TArray<TXmlElement>;
    FLineStyles: TArray<TXmlElement>;
    FBackgroundFillStyles: TArray<TXmlElement>;

    procedure ReadColorScheme(const ThemeXml: string);
    procedure ReadFontScheme(const ThemeXml: string);
    procedure ReadFormatScheme(const ThemeXml: string);
    class function LatinTypeface(const FontXml: string): string; static;
    class function StyleAt(const Styles: TArray<TXmlElement>; const Index: Integer; out Style: TXmlElement): Boolean; static;
  public
    /// <summary>
    /// Reads the theme part Part. The theme takes ownership of Part, whose
    /// relationships resolve the pictures of picture fills in the theme.
    /// A nil Part gives an empty theme.
    /// </summary>
    constructor Create(const Part: TPowerPointPart);
    destructor Destroy; override;

    /// <summary>
    /// The colour element (a:srgbClr, a:sysClr) of a scheme colour: dk1,
    /// lt1, dk2, lt2, accent1 to accent6, hlink or folHlink.
    /// </summary>
    function TryGetSchemeColor(const Name: string; out ColorElement: TXmlElement): Boolean;

    /// <summary>
    /// The typeface for a font reference: +mj-* is the major font, +mn-* the
    /// minor font, any other name is returned as it is.
    /// </summary>
    function ResolveTypeface(const Typeface: string): string;

    /// <summary>
    /// The fill style a p:style a:fillRef idx (1-based) or a p:bgRef idx
    /// (1001 and up for the background fill styles) points at.
    /// </summary>
    function TryGetFillStyle(const Index: Integer; out FillElement: TXmlElement): Boolean;

    /// <summary>
    /// The a:ln a p:style a:lnRef idx (1-based) points at.
    /// </summary>
    function TryGetLineStyle(const Index: Integer; out LineElement: TXmlElement): Boolean;

    property Part: TPowerPointPart read FPart;
    property MajorFont: string read FMajorFont;
    property MinorFont: string read FMinorFont;
  end;

implementation

uses
  System.SysUtils,
  Office4D.PowerPoint.XmlChildren;

const
  ElementColorScheme = 'a:clrScheme';
  ElementFontScheme = 'a:fontScheme';
  ElementMajorFont = 'a:majorFont';
  ElementMinorFont = 'a:minorFont';
  ElementLatin = 'a:latin';
  ElementFormatScheme = 'a:fmtScheme';
  ElementFillStyles = 'a:fillStyleLst';
  ElementLineStyles = 'a:lnStyleLst';
  ElementBackgroundFillStyles = 'a:bgFillStyleLst';
  AttributeTypeface = 'typeface';
  DrawingPrefix = 'a:';

  MajorFontPrefix = '+mj';
  MinorFontPrefix = '+mn';

  /// p:bgRef idx 1001 is the first background fill style; 1 to 999 index
  /// the ordinary fill styles.
  FirstBackgroundStyleIndex = 1001;

{ TPowerPointTheme }

constructor TPowerPointTheme.Create(const Part: TPowerPointPart);
begin
  inherited Create;
  FPart := Part;
  FColors := TDictionary<string, TXmlElement>.Create;

  if not Assigned(Part) then
    Exit;

  ReadColorScheme(Part.Xml);
  ReadFontScheme(Part.Xml);
  ReadFormatScheme(Part.Xml);
end;

destructor TPowerPointTheme.Destroy;
begin
  FColors.Free;
  FPart.Free;
  inherited;
end;

procedure TPowerPointTheme.ReadColorScheme(const ThemeXml: string);
begin
  var Scheme: TXmlElement;
  if not TXml.TryFindElement(ThemeXml, ElementColorScheme, Scheme) then
    Exit;

  for var Entry in TXmlChildren.All(Scheme.Inner) do
  begin
    const EntryName = TXmlChildren.NameOf(Entry);
    const ColorName = EntryName.Substring(Length(DrawingPrefix));
    const Colors = TXmlChildren.All(Entry.Inner);
    if Length(Colors) > 0 then
      FColors.AddOrSetValue(ColorName, Colors[0]);
  end;
end;

procedure TPowerPointTheme.ReadFontScheme(const ThemeXml: string);
begin
  var Scheme: TXmlElement;
  if not TXml.TryFindElement(ThemeXml, ElementFontScheme, Scheme) then
    Exit;

  var Font: TXmlElement;
  if TXmlChildren.TryGet(Scheme.Inner, ElementMajorFont, Font) then
    FMajorFont := LatinTypeface(Font.Inner);
  if TXmlChildren.TryGet(Scheme.Inner, ElementMinorFont, Font) then
    FMinorFont := LatinTypeface(Font.Inner);
end;

class function TPowerPointTheme.LatinTypeface(const FontXml: string): string;
begin
  var Latin: TXmlElement;
  if TXmlChildren.TryGet(FontXml, ElementLatin, Latin) then
    Result := Latin.Attribute(AttributeTypeface)
  else
    Result := '';
end;

procedure TPowerPointTheme.ReadFormatScheme(const ThemeXml: string);
begin
  var Scheme: TXmlElement;
  if not TXml.TryFindElement(ThemeXml, ElementFormatScheme, Scheme) then
    Exit;

  var List: TXmlElement;
  if TXmlChildren.TryGet(Scheme.Inner, ElementFillStyles, List) then
    FFillStyles := TXmlChildren.All(List.Inner);
  if TXmlChildren.TryGet(Scheme.Inner, ElementLineStyles, List) then
    FLineStyles := TXmlChildren.All(List.Inner);
  if TXmlChildren.TryGet(Scheme.Inner, ElementBackgroundFillStyles, List) then
    FBackgroundFillStyles := TXmlChildren.All(List.Inner);
end;

function TPowerPointTheme.TryGetSchemeColor(const Name: string; out ColorElement: TXmlElement): Boolean;
begin
  Result := FColors.TryGetValue(Name, ColorElement);
end;

function TPowerPointTheme.ResolveTypeface(const Typeface: string): string;
begin
  if Typeface.StartsWith(MajorFontPrefix) then
    Exit(FMajorFont);
  if Typeface.StartsWith(MinorFontPrefix) then
    Exit(FMinorFont);
  Result := Typeface;
end;

function TPowerPointTheme.TryGetFillStyle(const Index: Integer; out FillElement: TXmlElement): Boolean;
begin
  const IsBackgroundStyle = (Index >= FirstBackgroundStyleIndex);
  if IsBackgroundStyle then
    Result := StyleAt(FBackgroundFillStyles, Index - FirstBackgroundStyleIndex, FillElement)
  else
    Result := StyleAt(FFillStyles, Index - 1, FillElement);
end;

function TPowerPointTheme.TryGetLineStyle(const Index: Integer; out LineElement: TXmlElement): Boolean;
begin
  Result := StyleAt(FLineStyles, Index - 1, LineElement);
end;

class function TPowerPointTheme.StyleAt(const Styles: TArray<TXmlElement>; const Index: Integer; out Style: TXmlElement): Boolean;
begin
  Result := ((Index >= 0) and (Index < Length(Styles)));
  if Result then
    Style := Styles[Index];
end;

end.
