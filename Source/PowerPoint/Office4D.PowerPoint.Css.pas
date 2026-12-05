unit Office4D.PowerPoint.Css;

interface

uses
  Office4D.PowerPoint;

type
  /// <summary>
  /// Turns resolved slide values into CSS and HTML text. Only values that
  /// pass the checks here reach the page: colours of six hex digits and font
  /// names of letters, digits, spaces, hyphens and underscores, so a value
  /// from a file cannot inject CSS.
  /// </summary>
  TPowerPointCss = record
  public
    /// <summary>
    /// The highest number an a:buAutoNum list can start at (ST_TextBulletStartAtNum).
    /// Above it AutoNumber writes arabic digits, so a label stays short.
    /// </summary>
    const MaxAutoNumber = 32767;

    class function IsHexColor(const Value: string): Boolean; static;
    class function IsSafeFontName(const Value: string): Boolean; static;

    /// <summary>
    /// '#RRGGBB', or rgba() when Opacity is below 1. Empty for a value that
    /// is no hex colour.
    /// </summary>
    class function Color(const Hex: string; const Opacity: Double = 1): string; static;

    /// <summary>
    /// The CSS background value of a solid or gradient fill, empty for any
    /// other fill. Picture fills need an element of their own.
    /// </summary>
    class function Background(const Fill: TPowerPointFill): string; static;

    /// <summary>
    /// A number with up to three decimals and a dot, whatever the locale.
    /// </summary>
    class function Number(const Value: Double): string; static;

    class function HtmlText(const Value: string): string; static;
    class function ImageMimeType(const Extension: string; out MimeType: string): Boolean; static;
    class function DataUri(const Picture: TPowerPointPicture): string; static;

    /// <summary>
    /// The SVG filter values (feColorMatrix) that draw an image in shades
    /// between Dark and Light by its luminance, as a DrawingML duotone does.
    /// </summary>
    class function DuotoneMatrix(const Dark, Light: string): string; static;

    /// <summary>
    /// The label of number Value in an a:buAutoNum scheme (arabicPeriod gives
    /// '3.', alphaLcParenR 'c)', romanUcPeriod 'III.').
    /// </summary>
    class function AutoNumber(const Scheme: string; const Value: Integer): string; static;
  end;

implementation

uses
  System.SysUtils,
  System.Character,
  System.Math,
  System.NetEncoding;

const
  HexColorLength = 6;
  NoLineBreaks = 0;
  OoxmlToCssAngle = 90;
  RomanValues: array[0..12] of Integer = (1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1);
  RomanDigits: array[0..12] of string = ('M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V', 'IV', 'I');
  LuminanceWeights: array[0..2] of Double = (0.2126, 0.7152, 0.0722);
  AlphabetLength = 26;

  SchemeArabic = 'arabic';
  SchemeAlphaLower = 'alphaLc';
  SchemeAlphaUpper = 'alphaUc';
  SchemeRomanLower = 'romanLc';
  SchemeRomanUpper = 'romanUc';
  SuffixParenBoth = 'ParenBoth';
  SuffixParenRight = 'ParenR';
  SuffixPlain = 'Plain';

{ TPowerPointCss }

class function TPowerPointCss.IsHexColor(const Value: string): Boolean;
begin
  const HasColorLength = (Value.Length = HexColorLength);
  if not HasColorLength then
    Exit(False);

  for var Character in Value do
  begin
    const IsHexDigit = CharInSet(Character, ['0'..'9', 'a'..'f', 'A'..'F']);
    if not IsHexDigit then
      Exit(False);
  end;
  Result := True;
end;

class function TPowerPointCss.IsSafeFontName(const Value: string): Boolean;
begin
  if Value.Trim.IsEmpty then
    Exit(False);

  for var Character in Value do
  begin
    const IsAllowed = (Character.IsLetterOrDigit or CharInSet(Character, [' ', '-', '_']));
    if not IsAllowed then
      Exit(False);
  end;
  Result := True;
end;

class function TPowerPointCss.Color(const Hex: string; const Opacity: Double): string;
begin
  if not IsHexColor(Hex) then
    Exit('');

  const IsOpaque = (Opacity >= 1);
  if IsOpaque then
    Exit('#' + Hex.ToUpper);

  const Red = StrToInt('$' + Hex.Substring(0, 2));
  const Green = StrToInt('$' + Hex.Substring(2, 2));
  const Blue = StrToInt('$' + Hex.Substring(4, 2));
  Result := Format('rgba(%d,%d,%d,%s)', [Red, Green, Blue, Number(EnsureRange(Opacity, 0, 1))]);
end;

class function TPowerPointCss.Background(const Fill: TPowerPointFill): string;
begin
  case Fill.Kind of
    TPowerPointFillKind.Solid:
      Result := Color(Fill.Color, Fill.Opacity);
    TPowerPointFillKind.Gradient:
    begin
      var Stops := '';
      for var Stop in Fill.Stops do
      begin
        const StopColor = Color(Stop.Color, Stop.Opacity);
        if not StopColor.IsEmpty then
          Stops := Stops + Format(',%s %s%%', [StopColor, Number(Stop.Position * 100)]);
      end;

      if Stops.IsEmpty then
        Exit('');

      if Fill.IsRadial then
        Result := Format('radial-gradient(circle at %s%% %s%%%s)', [Number(Fill.FocusX * 100), Number(Fill.FocusY * 100), Stops])
      else
        Result := Format('linear-gradient(%sdeg%s)', [Number(Fill.Angle + OoxmlToCssAngle), Stops]);
    end;
    TPowerPointFillKind.None,
    TPowerPointFillKind.Picture:
      Result := '';
  else
    raise ENotSupportedException.CreateFmt('Unsupported fill kind: %d', [Ord(Fill.Kind)]);
  end;
end;

class function TPowerPointCss.Number(const Value: Double): string;
begin
  Result := FormatFloat('0.###', Value, TFormatSettings.Invariant);
end;

class function TPowerPointCss.HtmlText(const Value: string): string;
begin
  Result := Value;
  Result := Result.Replace('&', '&amp;');
  Result := Result.Replace('<', '&lt;');
  Result := Result.Replace('>', '&gt;');
  Result := Result.Replace('"', '&quot;');
  Result := Result.Replace('''', '&#39;');
end;

class function TPowerPointCss.ImageMimeType(const Extension: string; out MimeType: string): Boolean;
begin
  const Lower = Extension.ToLower;
  Result := True;

  if Lower = 'png' then
    MimeType := 'image/png'
  else if (Lower = 'jpg') or (Lower = 'jpeg') then
    MimeType := 'image/jpeg'
  else if Lower = 'gif' then
    MimeType := 'image/gif'
  else if Lower = 'bmp' then
    MimeType := 'image/bmp'
  else if Lower = 'webp' then
    MimeType := 'image/webp'
  else if Lower = 'svg' then
    MimeType := 'image/svg+xml'
  else
    Result := False;
end;

// Only formats a browser shows get a data URI; a picture in another format
// (EMF, WMF, TIFF) gives an empty string.
class function TPowerPointCss.DataUri(const Picture: TPowerPointPicture): string;
begin
  var MimeType: string;
  const CanShow = ((Length(Picture.Data) > 0) and ImageMimeType(Picture.Extension, MimeType));
  if not CanShow then
    Exit('');

  const Encoding = TBase64Encoding.Create(NoLineBreaks);
  try
    Result := Format('data:%s;base64,%s', [MimeType, Encoding.EncodeBytesToString(Picture.Data)]);
  finally
    Encoding.Free;
  end;
end;

class function TPowerPointCss.DuotoneMatrix(const Dark, Light: string): string;
begin
  if not (IsHexColor(Dark) and IsHexColor(Light)) then
    Exit('');

  var Rows := '';
  for var Channel := 0 to 2 do
  begin
    const DarkValue = StrToInt('$' + Dark.Substring(Channel * 2, 2)) / 255;
    const LightValue = StrToInt('$' + Light.Substring(Channel * 2, 2)) / 255;
    const Spread = LightValue - DarkValue;
    Rows := Rows + Format('%s %s %s 0 %s ', [Number(Spread * LuminanceWeights[0]),
                                             Number(Spread * LuminanceWeights[1]),
                                             Number(Spread * LuminanceWeights[2]),
                                             Number(DarkValue)]);
  end;
  Result := Rows + '0 0 0 1 0';
end;

class function TPowerPointCss.AutoNumber(const Scheme: string; const Value: Integer): string;
begin
  var Digits: string;
  if Value > MaxAutoNumber then
  begin
    Digits := Value.ToString;
  end
  else if Scheme.StartsWith(SchemeAlphaLower) or Scheme.StartsWith(SchemeAlphaUpper) then
  begin
    const LetterIndex = (Max(Value, 1) - 1) mod AlphabetLength;
    const Repeats = (Max(Value, 1) - 1) div AlphabetLength + 1;
    Digits := StringOfChar(Char(Ord('a') + LetterIndex), Repeats);
    if Scheme.StartsWith(SchemeAlphaUpper) then
      Digits := Digits.ToUpper;
  end
  else if Scheme.StartsWith(SchemeRomanLower) or Scheme.StartsWith(SchemeRomanUpper) then
  begin
    var Remaining := Max(Value, 1);
    Digits := '';
    for var Index := Low(RomanValues) to High(RomanValues) do
    begin
      while Remaining >= RomanValues[Index] do
      begin
        Digits := Digits + RomanDigits[Index];
        Dec(Remaining, RomanValues[Index]);
      end;
    end;
    if Scheme.StartsWith(SchemeRomanLower) then
      Digits := Digits.ToLower;
  end
  else
  begin
    Digits := Value.ToString;
  end;

  if Scheme.EndsWith(SuffixParenBoth) then
    Result := Format('(%s)', [Digits])
  else if Scheme.EndsWith(SuffixParenRight) then
    Result := Format('%s)', [Digits])
  else if Scheme.EndsWith(SuffixPlain) then
    Result := Digits
  else
    Result := Format('%s.', [Digits]);

  const IsKnownScheme = (Scheme.StartsWith(SchemeArabic) or Scheme.StartsWith(SchemeAlphaLower) or
                         Scheme.StartsWith(SchemeAlphaUpper) or Scheme.StartsWith(SchemeRomanLower) or
                         Scheme.StartsWith(SchemeRomanUpper));
  if not IsKnownScheme then
    Result := Format('%d.', [Value]);
end;

end.
