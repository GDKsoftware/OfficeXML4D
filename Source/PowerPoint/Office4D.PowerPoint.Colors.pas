unit Office4D.PowerPoint.Colors;

interface

uses
  System.Generics.Collections,
  Office4D.Xml,
  Office4D.PowerPoint.Theme;

type
  /// <summary>
  /// An sRGB colour with channels and opacity (Alpha) from 0 to 1, and the colour models the
  /// DrawingML colour transforms work in: HSL for lumMod, satMod and hueMod,
  /// linear RGB for tint and shade.
  /// </summary>
  TPowerPointRgb = record
  public
    R: Double;
    G: Double;
    B: Double;
    Alpha: Double;

    class function Create(const R, G, B: Double): TPowerPointRgb; static;
    class function TryFromHex(const Hex: string; out Color: TPowerPointRgb): Boolean; static;
    class function FromHsl(const Hue, Saturation, Luminance: Double): TPowerPointRgb; static;
    class function ToLinear(const Channel: Double): Double; static;
    class function ToGamma(const Channel: Double): Double; static;

    function ToHex: string;
    procedure ToHsl(out Hue, Saturation, Luminance: Double);
    function Tinted(const Amount: Double): TPowerPointRgb;
    function Shaded(const Amount: Double): TPowerPointRgb;
  end;

  /// <summary>
  /// Turns a DrawingML colour element into six hex digits: a:srgbClr,
  /// a:schemeClr (through the colour map and the theme), a:sysClr, a:prstClr,
  /// a:scrgbClr and a:hslClr, with the transforms inside them applied (tint,
  /// shade, lumMod, lumOff, satMod, satOff, hueMod, hueOff, alpha, comp, inv,
  /// gray). phClr, the placeholder colour of the theme's style matrix, is the
  /// colour the referring p:style or p:bgRef supplies.
  /// </summary>
  TPowerPointColorResolver = class
  private
    FTheme: TPowerPointTheme;
    FColorMap: TDictionary<string, string>;

    function TryBaseColor(const ColorElement: TXmlElement; const PlaceholderColor: string; out Color: TPowerPointRgb): Boolean;
    function TrySchemeColor(const Name, PlaceholderColor: string; out Color: TPowerPointRgb): Boolean;
    class function TryLiteralColor(const ColorElement: TXmlElement; out Color: TPowerPointRgb): Boolean; static;
    class function TryPresetColor(const Name: string; out Color: TPowerPointRgb): Boolean; static;
    class function IsColorElement(const Name: string): Boolean; static;
    class procedure ApplyTransform(const Transform: TXmlElement; var Color: TPowerPointRgb); static;
    class function Fraction(const Element: TXmlElement): Double; static;
    class function Clamp(const Value: Double): Double; static;
  public
    /// <summary>
    /// A resolver for Theme with the default colour map (bg1 is lt1, tx1 is
    /// dk1, bg2 is lt2, tx2 is dk2). Theme stays owned by the caller.
    /// </summary>
    constructor Create(const Theme: TPowerPointTheme);
    destructor Destroy; override;

    /// <summary>
    /// Takes the mappings a p:clrMap or a:overrideClrMapping tag states.
    /// </summary>
    procedure ApplyColorMap(const ColorMapTag: string);

    /// <summary>
    /// Resolves the first colour element among the children of the element
    /// whose content is ContainerXml (a:solidFill, a:gs, a:fontRef, ...).
    /// Alpha runs from 0 to 1.
    /// </summary>
    function TryResolve(const ContainerXml, PlaceholderColor: string; out Color: string; out Alpha: Double): Boolean; overload;
    function TryResolve(const ContainerXml: string; out Color: string): Boolean; overload;
    function TryResolveElement(const ColorElement: TXmlElement; const PlaceholderColor: string;
                               out Color: string; out Alpha: Double): Boolean;

    property Theme: TPowerPointTheme read FTheme;
  end;

implementation

uses
  System.SysUtils,
  System.Math,
  Office4D.PowerPoint.XmlChildren;

const
  ElementRgb = 'a:srgbClr';
  ElementScheme = 'a:schemeClr';
  ElementSystem = 'a:sysClr';
  ElementPreset = 'a:prstClr';
  ElementScRgb = 'a:scrgbClr';
  ElementHsl = 'a:hslClr';

  ElementTint = 'a:tint';
  ElementShade = 'a:shade';
  ElementLuminanceModulation = 'a:lumMod';
  ElementLuminanceOffset = 'a:lumOff';
  ElementSaturationModulation = 'a:satMod';
  ElementSaturationOffset = 'a:satOff';
  ElementHueModulation = 'a:hueMod';
  ElementHueOffset = 'a:hueOff';
  ElementAlpha = 'a:alpha';
  ElementAlphaModulation = 'a:alphaMod';
  ElementAlphaOffset = 'a:alphaOff';
  ElementComplement = 'a:comp';
  ElementInverse = 'a:inv';
  ElementGray = 'a:gray';

  AttributeValue = 'val';
  AttributeLastColor = 'lastClr';
  AttributeRed = 'r';
  AttributeGreen = 'g';
  AttributeBlue = 'b';
  AttributeHue = 'hue';
  AttributeSaturation = 'sat';
  AttributeLuminance = 'lum';

  PlaceholderColorName = 'phClr';
  SystemWindowText = 'windowText';
  SystemWindow = 'window';

  /// DrawingML percentages are in thousandths of a percent.
  PercentScale = 100000;

  /// DrawingML angles are in 60000ths of a degree.
  AngleScale = 60000;
  FullCircle = 360;
  HalfCircle = 180;
  HexColorLength = 6;

  ColorMapNames: array[0..11] of string = ('bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3',
                                           'accent4', 'accent5', 'accent6', 'hlink', 'folHlink');

  DefaultColorMap: array[0..3, 0..1] of string = (('bg1', 'lt1'), ('tx1', 'dk1'), ('bg2', 'lt2'), ('tx2', 'dk2'));

  PresetColors: array[0..15, 0..1] of string = (
    ('black', '000000'), ('white', 'FFFFFF'), ('red', 'FF0000'), ('green', '008000'),
    ('blue', '0000FF'), ('yellow', 'FFFF00'), ('cyan', '00FFFF'), ('magenta', 'FF00FF'),
    ('gray', '808080'), ('grey', '808080'), ('darkGray', 'A9A9A9'), ('lightGray', 'D3D3D3'),
    ('orange', 'FFA500'), ('purple', '800080'), ('brown', 'A52A2A'), ('navy', '000080'));

  LuminanceRed = 0.2126;
  LuminanceGreen = 0.7152;
  LuminanceBlue = 0.0722;

{ TPowerPointRgb }

class function TPowerPointRgb.Create(const R, G, B: Double): TPowerPointRgb;
begin
  Result.R := R;
  Result.G := G;
  Result.B := B;
  Result.Alpha := 1;
end;

class function TPowerPointRgb.TryFromHex(const Hex: string; out Color: TPowerPointRgb): Boolean;
begin
  const HasLength = (Hex.Length = HexColorLength);
  if not HasLength then
    Exit(False);

  var Red, Green, Blue: Integer;
  const IsHex = (TryStrToInt('$' + Hex.Substring(0, 2), Red) and
                 TryStrToInt('$' + Hex.Substring(2, 2), Green) and
                 TryStrToInt('$' + Hex.Substring(4, 2), Blue));
  if not IsHex then
    Exit(False);

  Color := TPowerPointRgb.Create(Red / 255, Green / 255, Blue / 255);
  Result := True;
end;

function TPowerPointRgb.ToHex: string;
begin
  const Red = Round(EnsureRange(R, 0, 1) * 255);
  const Green = Round(EnsureRange(G, 0, 1) * 255);
  const Blue = Round(EnsureRange(B, 0, 1) * 255);
  Result := Format('%.2X%.2X%.2X', [Red, Green, Blue]);
end;

procedure TPowerPointRgb.ToHsl(out Hue, Saturation, Luminance: Double);
begin
  const MaxChannel = Max(R, Max(G, B));
  const MinChannel = Min(R, Min(G, B));
  const Delta = MaxChannel - MinChannel;
  Luminance := (MaxChannel + MinChannel) / 2;

  const IsGray = (Delta = 0);
  if IsGray then
  begin
    Hue := 0;
    Saturation := 0;
    Exit;
  end;

  if Luminance < 0.5 then
    Saturation := Delta / (MaxChannel + MinChannel)
  else
    Saturation := Delta / (2 - MaxChannel - MinChannel);

  if MaxChannel = R then
    Hue := (G - B) / Delta
  else if MaxChannel = G then
    Hue := 2 + (B - R) / Delta
  else
    Hue := 4 + (R - G) / Delta;

  Hue := Hue * 60;
  if Hue < 0 then
    Hue := Hue + FullCircle;
end;

class function TPowerPointRgb.FromHsl(const Hue, Saturation, Luminance: Double): TPowerPointRgb;
begin
  const IsGray = (Saturation = 0);
  if IsGray then
    Exit(TPowerPointRgb.Create(Luminance, Luminance, Luminance));

  var Upper: Double;
  if Luminance < 0.5 then
    Upper := Luminance * (1 + Saturation)
  else
    Upper := Luminance + Saturation - Luminance * Saturation;
  const Lower = 2 * Luminance - Upper;
  const HueFraction = Hue / FullCircle;

  const Channels: TArray<Double> = [HueFraction + 1 / 3, HueFraction, HueFraction - 1 / 3];
  var Values: TArray<Double>;
  SetLength(Values, Length(Channels));
  for var Index := 0 to High(Channels) do
  begin
    var Position := Channels[Index];
    if Position < 0 then
      Position := Position + 1;
    if Position > 1 then
      Position := Position - 1;

    if Position < 1 / 6 then
      Values[Index] := Lower + (Upper - Lower) * 6 * Position
    else if Position < 1 / 2 then
      Values[Index] := Upper
    else if Position < 2 / 3 then
      Values[Index] := Lower + (Upper - Lower) * (2 / 3 - Position) * 6
    else
      Values[Index] := Lower;
  end;

  Result := TPowerPointRgb.Create(Values[0], Values[1], Values[2]);
end;

// sRGB to linear light and back, the space DrawingML applies tint and shade in.
class function TPowerPointRgb.ToLinear(const Channel: Double): Double;
begin
  if Channel <= 0.04045 then
    Result := Channel / 12.92
  else
    Result := Power((Channel + 0.055) / 1.055, 2.4);
end;

class function TPowerPointRgb.ToGamma(const Channel: Double): Double;
begin
  if Channel <= 0.0031308 then
    Result := Channel * 12.92
  else
    Result := 1.055 * Power(Channel, 1 / 2.4) - 0.055;
end;

function TPowerPointRgb.Tinted(const Amount: Double): TPowerPointRgb;
begin
  Result.R := ToGamma(1 - (1 - ToLinear(R)) * Amount);
  Result.G := ToGamma(1 - (1 - ToLinear(G)) * Amount);
  Result.B := ToGamma(1 - (1 - ToLinear(B)) * Amount);
  Result.Alpha := Alpha;
end;

function TPowerPointRgb.Shaded(const Amount: Double): TPowerPointRgb;
begin
  Result.R := ToGamma(ToLinear(R) * Amount);
  Result.G := ToGamma(ToLinear(G) * Amount);
  Result.B := ToGamma(ToLinear(B) * Amount);
  Result.Alpha := Alpha;
end;

{ TPowerPointColorResolver }

constructor TPowerPointColorResolver.Create(const Theme: TPowerPointTheme);
begin
  inherited Create;
  FTheme := Theme;
  FColorMap := TDictionary<string, string>.Create;
  for var Index := Low(DefaultColorMap) to High(DefaultColorMap) do
    FColorMap.AddOrSetValue(DefaultColorMap[Index, 0], DefaultColorMap[Index, 1]);
end;

destructor TPowerPointColorResolver.Destroy;
begin
  FColorMap.Free;
  inherited;
end;

procedure TPowerPointColorResolver.ApplyColorMap(const ColorMapTag: string);
begin
  for var Name in ColorMapNames do
  begin
    var Target: string;
    if TXml.TryGetAttribute(ColorMapTag, Name, Target) and not Target.IsEmpty then
      FColorMap.AddOrSetValue(Name, Target);
  end;
end;

function TPowerPointColorResolver.TryResolve(const ContainerXml, PlaceholderColor: string; out Color: string; out Alpha: Double): Boolean;
begin
  for var Child in TXmlChildren.All(ContainerXml) do
  begin
    if IsColorElement(TXmlChildren.NameOf(Child)) then
      Exit(TryResolveElement(Child, PlaceholderColor, Color, Alpha));
  end;
  Result := False;
end;

function TPowerPointColorResolver.TryResolve(const ContainerXml: string; out Color: string): Boolean;
begin
  var Alpha: Double;
  Result := TryResolve(ContainerXml, '', Color, Alpha);
end;

function TPowerPointColorResolver.TryResolveElement(const ColorElement: TXmlElement; const PlaceholderColor: string;
                                                    out Color: string; out Alpha: Double): Boolean;
begin
  var Rgb: TPowerPointRgb;
  if not TryBaseColor(ColorElement, PlaceholderColor, Rgb) then
    Exit(False);

  for var Transform in TXmlChildren.All(ColorElement.Inner) do
    ApplyTransform(Transform, Rgb);

  Color := Rgb.ToHex;
  Alpha := Clamp(Rgb.Alpha);
  Result := True;
end;

function TPowerPointColorResolver.TryBaseColor(const ColorElement: TXmlElement; const PlaceholderColor: string;
                                               out Color: TPowerPointRgb): Boolean;
begin
  const Name = TXmlChildren.NameOf(ColorElement);
  if Name = ElementScheme then
    Result := TrySchemeColor(ColorElement.Attribute(AttributeValue), PlaceholderColor, Color)
  else
    Result := TryLiteralColor(ColorElement, Color);
end;

function TPowerPointColorResolver.TrySchemeColor(const Name, PlaceholderColor: string; out Color: TPowerPointRgb): Boolean;
begin
  if Name = PlaceholderColorName then
    Exit(TPowerPointRgb.TryFromHex(PlaceholderColor, Color));

  var ThemeName := Name;
  var Mapped: string;
  if FColorMap.TryGetValue(Name, Mapped) then
    ThemeName := Mapped;

  var ThemeColor: TXmlElement;
  const HasThemeColor = (Assigned(FTheme) and FTheme.TryGetSchemeColor(ThemeName, ThemeColor));
  if not HasThemeColor then
    Exit(False);

  // A theme colour is a literal colour; a scheme colour there would loop.
  if not TryLiteralColor(ThemeColor, Color) then
    Exit(False);

  for var Transform in TXmlChildren.All(ThemeColor.Inner) do
    ApplyTransform(Transform, Color);
  Color.Alpha := 1;
  Result := True;
end;

class function TPowerPointColorResolver.TryLiteralColor(const ColorElement: TXmlElement; out Color: TPowerPointRgb): Boolean;
begin
  const Name = TXmlChildren.NameOf(ColorElement);

  if Name = ElementRgb then
    Exit(TPowerPointRgb.TryFromHex(ColorElement.Attribute(AttributeValue), Color));

  if Name = ElementSystem then
  begin
    if TPowerPointRgb.TryFromHex(ColorElement.Attribute(AttributeLastColor), Color) then
      Exit(True);

    const SystemName = ColorElement.Attribute(AttributeValue);
    if SystemName = SystemWindowText then
      Exit(TPowerPointRgb.TryFromHex('000000', Color));
    if SystemName = SystemWindow then
      Exit(TPowerPointRgb.TryFromHex('FFFFFF', Color));
    Exit(False);
  end;

  if Name = ElementPreset then
    Exit(TryPresetColor(ColorElement.Attribute(AttributeValue), Color));

  if Name = ElementScRgb then
  begin
    const Red = StrToIntDef(ColorElement.Attribute(AttributeRed), 0) / PercentScale;
    const Green = StrToIntDef(ColorElement.Attribute(AttributeGreen), 0) / PercentScale;
    const Blue = StrToIntDef(ColorElement.Attribute(AttributeBlue), 0) / PercentScale;
    Color := TPowerPointRgb.Create(TPowerPointRgb.ToGamma(Clamp(Red)),
                                   TPowerPointRgb.ToGamma(Clamp(Green)),
                                   TPowerPointRgb.ToGamma(Clamp(Blue)));
    Exit(True);
  end;

  if Name = ElementHsl then
  begin
    const Hue = StrToIntDef(ColorElement.Attribute(AttributeHue), 0) / AngleScale;
    const Saturation = StrToIntDef(ColorElement.Attribute(AttributeSaturation), 0) / PercentScale;
    const Luminance = StrToIntDef(ColorElement.Attribute(AttributeLuminance), 0) / PercentScale;
    Color := TPowerPointRgb.FromHsl(Hue, Clamp(Saturation), Clamp(Luminance));
    Exit(True);
  end;

  Result := False;
end;

class function TPowerPointColorResolver.TryPresetColor(const Name: string; out Color: TPowerPointRgb): Boolean;
begin
  for var Index := Low(PresetColors) to High(PresetColors) do
  begin
    if SameText(PresetColors[Index, 0], Name) then
      Exit(TPowerPointRgb.TryFromHex(PresetColors[Index, 1], Color));
  end;
  Result := False;
end;

class function TPowerPointColorResolver.IsColorElement(const Name: string): Boolean;
begin
  Result := ((Name = ElementRgb) or (Name = ElementScheme) or (Name = ElementSystem) or
             (Name = ElementPreset) or (Name = ElementScRgb) or (Name = ElementHsl));
end;

class procedure TPowerPointColorResolver.ApplyTransform(const Transform: TXmlElement; var Color: TPowerPointRgb);
begin
  const Name = TXmlChildren.NameOf(Transform);
  const Amount = Fraction(Transform);

  if Name = ElementTint then
  begin
    Color := Color.Tinted(Amount);
    Exit;
  end;

  if Name = ElementShade then
  begin
    Color := Color.Shaded(Amount);
    Exit;
  end;

  if Name = ElementAlpha then
  begin
    Color.Alpha := Amount;
    Exit;
  end;

  if Name = ElementAlphaModulation then
  begin
    Color.Alpha := Color.Alpha * Amount;
    Exit;
  end;

  if Name = ElementAlphaOffset then
  begin
    Color.Alpha := Color.Alpha + Amount;
    Exit;
  end;

  if Name = ElementInverse then
  begin
    const Opacity = Color.Alpha;
    Color := TPowerPointRgb.Create(1 - Color.R, 1 - Color.G, 1 - Color.B);
    Color.Alpha := Opacity;
    Exit;
  end;

  if Name = ElementGray then
  begin
    const Gray = LuminanceRed * Color.R + LuminanceGreen * Color.G + LuminanceBlue * Color.B;
    const Opacity = Color.Alpha;
    Color := TPowerPointRgb.Create(Gray, Gray, Gray);
    Color.Alpha := Opacity;
    Exit;
  end;

  var Hue, Saturation, Luminance: Double;
  Color.ToHsl(Hue, Saturation, Luminance);

  if Name = ElementLuminanceModulation then
    Luminance := Luminance * Amount
  else if Name = ElementLuminanceOffset then
    Luminance := Luminance + Amount
  else if Name = ElementSaturationModulation then
    Saturation := Saturation * Amount
  else if Name = ElementSaturationOffset then
    Saturation := Saturation + Amount
  else if Name = ElementHueModulation then
    Hue := Hue * Amount
  else if Name = ElementHueOffset then
    Hue := Hue + StrToIntDef(Transform.Attribute(AttributeValue), 0) / AngleScale
  else if Name = ElementComplement then
    Hue := Hue + HalfCircle
  else
    Exit;

  while Hue >= FullCircle do
    Hue := Hue - FullCircle;
  while Hue < 0 do
    Hue := Hue + FullCircle;

  const Opacity = Color.Alpha;
  Color := TPowerPointRgb.FromHsl(Hue, Clamp(Saturation), Clamp(Luminance));
  Color.Alpha := Opacity;
end;

class function TPowerPointColorResolver.Fraction(const Element: TXmlElement): Double;
begin
  Result := StrToIntDef(Element.Attribute(AttributeValue), PercentScale) / PercentScale;
end;

class function TPowerPointColorResolver.Clamp(const Value: Double): Double;
begin
  Result := EnsureRange(Value, 0, 1);
end;

end.
