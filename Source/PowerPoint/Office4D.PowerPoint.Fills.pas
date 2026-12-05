unit Office4D.PowerPoint.Fills;

interface

uses
  Office4D.Xml,
  Office4D.PowerPoint,
  Office4D.PowerPoint.Parts,
  Office4D.PowerPoint.Colors;

type
  /// <summary>
  /// Reads DrawingML fills and outlines into resolved TPowerPointFill and
  /// TPowerPointLine values: a:noFill, a:solidFill, a:gradFill, a:blipFill
  /// and a:pattFill (drawn as its foreground colour), the a:ln outline,
  /// references into the theme's style matrix (a:fillRef, a:lnRef) and slide
  /// backgrounds (p:bgPr, p:bgRef).
  /// </summary>
  TPowerPointFillReader = class
  private
    FColors: TPowerPointColorResolver;

    function ReadSolid(const FillElement: TXmlElement; const PlaceholderColor: string): TPowerPointFill;
    function ReadGradient(const FillElement: TXmlElement; const PlaceholderColor: string): TPowerPointFill;
    procedure ReadFocus(const Path: TXmlElement; var Fill: TPowerPointFill);
    function ReadPicture(const FillElement: TXmlElement; const Part: TPowerPointPart; const PlaceholderColor: string): TPowerPointFill;
    function ReadPattern(const FillElement: TXmlElement; const PlaceholderColor: string): TPowerPointFill;
    function TryReadFillElement(const FillElement: TXmlElement; const Part: TPowerPointPart;
                                const PlaceholderColor: string; out Fill: TPowerPointFill): Boolean;
    function ReferenceColor(const ReferenceElement: TXmlElement): string;
  public
    /// <summary>
    /// Colors stays owned by the caller.
    /// </summary>
    constructor Create(const Colors: TPowerPointColorResolver);

    /// <summary>
    /// The fill among the children of the element whose content is
    /// PropertiesXml (p:spPr, p:bgPr, a:tcPr, ...). False when it states none,
    /// so the fill is inherited. Part resolves the picture of a blip fill.
    /// </summary>
    function TryReadFill(const PropertiesXml: string; const Part: TPowerPointPart; out Fill: TPowerPointFill;
                         const PlaceholderColor: string = ''): Boolean;

    /// <summary>
    /// The outline (a:ln) among the children of PropertiesXml. False when
    /// there is no a:ln or it states no fill, so the outline is inherited.
    /// </summary>
    function TryReadLine(const PropertiesXml: string; out Line: TPowerPointLine; const PlaceholderColor: string = ''): Boolean;

    /// <summary>
    /// The fill an a:fillRef (or a p:bgRef) points at in the theme, its
    /// phClr replaced by the reference's own colour.
    /// </summary>
    function TryReadFillReference(const ReferenceElement: TXmlElement; out Fill: TPowerPointFill): Boolean;

    /// <summary>
    /// The outline an a:lnRef points at in the theme.
    /// </summary>
    function TryReadLineReference(const ReferenceElement: TXmlElement; out Line: TPowerPointLine): Boolean;

    /// <summary>
    /// The fill of a p:bg element's content: its p:bgPr or its p:bgRef.
    /// </summary>
    function TryReadBackground(const BackgroundXml: string; const Part: TPowerPointPart; out Fill: TPowerPointFill): Boolean;

    property Colors: TPowerPointColorResolver read FColors;
  end;

implementation

uses
  System.SysUtils,
  System.Math,
  System.Generics.Collections,
  System.Generics.Defaults,
  Office4D.PowerPoint.XmlChildren;

const
  ElementNoFill = 'a:noFill';
  ElementSolidFill = 'a:solidFill';
  ElementGradientFill = 'a:gradFill';
  ElementBlipFill = 'a:blipFill';
  ElementPatternFill = 'a:pattFill';
  ElementGroupFill = 'a:grpFill';
  ElementGradientStops = 'a:gsLst';
  ElementGradientStop = 'a:gs';
  ElementLinear = 'a:lin';
  ElementPath = 'a:path';
  ElementFillToRectangle = 'a:fillToRect';
  ElementBlip = 'a:blip';
  ElementDuotone = 'a:duotone';
  ElementForeground = 'a:fgClr';
  ElementLine = 'a:ln';
  ElementBackgroundProperties = 'p:bgPr';
  ElementBackgroundReference = 'p:bgRef';

  AttributePosition = 'pos';
  AttributeAngle = 'ang';
  AttributeEmbed = 'r:embed';
  AttributeWidth = 'w';
  AttributeIndex = 'idx';
  AttributeLeft = 'l';
  AttributeTop = 't';
  AttributeRight = 'r';
  AttributeBottom = 'b';

  PercentScale = 100000;
  AngleScale = 60000;

  /// a:ln without a w attribute is 0.75 point wide.
  DefaultLineWidth = 9525;

  NoStyleIndex = 0;

{ TPowerPointFillReader }

constructor TPowerPointFillReader.Create(const Colors: TPowerPointColorResolver);
begin
  inherited Create;
  FColors := Colors;
end;

function TPowerPointFillReader.TryReadFill(const PropertiesXml: string; const Part: TPowerPointPart;
                                           out Fill: TPowerPointFill; const PlaceholderColor: string): Boolean;
begin
  for var Child in TXmlChildren.All(PropertiesXml) do
  begin
    if TryReadFillElement(Child, Part, PlaceholderColor, Fill) then
      Exit(True);
  end;
  Result := False;
end;

function TPowerPointFillReader.TryReadFillElement(const FillElement: TXmlElement; const Part: TPowerPointPart;
                                                  const PlaceholderColor: string; out Fill: TPowerPointFill): Boolean;
begin
  const Name = TXmlChildren.NameOf(FillElement);
  Result := True;

  if (Name = ElementNoFill) or (Name = ElementGroupFill) then
    Fill := TPowerPointFill.None
  else if Name = ElementSolidFill then
    Fill := ReadSolid(FillElement, PlaceholderColor)
  else if Name = ElementGradientFill then
    Fill := ReadGradient(FillElement, PlaceholderColor)
  else if Name = ElementBlipFill then
    Fill := ReadPicture(FillElement, Part, PlaceholderColor)
  else if Name = ElementPatternFill then
    Fill := ReadPattern(FillElement, PlaceholderColor)
  else
    Result := False;
end;

function TPowerPointFillReader.ReadSolid(const FillElement: TXmlElement; const PlaceholderColor: string): TPowerPointFill;
begin
  var Color: string;
  var Alpha: Double;
  if FColors.TryResolve(FillElement.Inner, PlaceholderColor, Color, Alpha) then
    Result := TPowerPointFill.Solid(Color, Alpha)
  else
    Result := TPowerPointFill.None;
end;

function TPowerPointFillReader.ReadGradient(const FillElement: TXmlElement; const PlaceholderColor: string): TPowerPointFill;
begin
  Result := TPowerPointFill.None;

  var StopList: TXmlElement;
  if not TXmlChildren.TryGet(FillElement.Inner, ElementGradientStops, StopList) then
    Exit;

  var Stops: TArray<TPowerPointGradientStop> := [];
  for var Stop in TXmlChildren.Named(StopList.Inner, ElementGradientStop) do
  begin
    var Color: string;
    var Alpha: Double;
    if FColors.TryResolve(Stop.Inner, PlaceholderColor, Color, Alpha) then
    begin
      const Position = StrToIntDef(Stop.Attribute(AttributePosition), 0) / PercentScale;
      Stops := Stops + [TPowerPointGradientStop.Create(Position, Color, Alpha)];
    end;
  end;

  if Length(Stops) = 0 then
    Exit;

  TArray.Sort<TPowerPointGradientStop>(Stops, TComparer<TPowerPointGradientStop>.Construct(
    function(const Left, Right: TPowerPointGradientStop): Integer
    begin
      Result := CompareValue(Left.Position, Right.Position);
    end));

  Result.Kind := TPowerPointFillKind.Gradient;
  Result.Stops := Stops;
  Result.Color := Stops[0].Color;

  var Linear: TXmlElement;
  var Path: TXmlElement;
  if TXmlChildren.TryGet(FillElement.Inner, ElementLinear, Linear) then
    Result.Angle := StrToInt64Def(Linear.Attribute(AttributeAngle), 0) / AngleScale
  else if TXmlChildren.TryGet(FillElement.Inner, ElementPath, Path) then
    ReadFocus(Path, Result);
end;

// A path gradient radiates from its a:fillToRect: l and r inset that
// rectangle from the left and right edge, t and b from the top and bottom.
procedure TPowerPointFillReader.ReadFocus(const Path: TXmlElement; var Fill: TPowerPointFill);
begin
  Fill.IsRadial := True;

  var FocusRectangle: TXmlElement;
  if not TXmlChildren.TryGet(Path.Inner, ElementFillToRectangle, FocusRectangle) then
    Exit;

  const Left = StrToIntDef(FocusRectangle.Attribute(AttributeLeft), 0) / PercentScale;
  const Top = StrToIntDef(FocusRectangle.Attribute(AttributeTop), 0) / PercentScale;
  const Right = StrToIntDef(FocusRectangle.Attribute(AttributeRight), 0) / PercentScale;
  const Bottom = StrToIntDef(FocusRectangle.Attribute(AttributeBottom), 0) / PercentScale;
  Fill.FocusX := (Left + 1 - Right) / 2;
  Fill.FocusY := (Top + 1 - Bottom) / 2;
end;

function TPowerPointFillReader.ReadPicture(const FillElement: TXmlElement; const Part: TPowerPointPart;
                                           const PlaceholderColor: string): TPowerPointFill;
begin
  Result := TPowerPointFill.None;

  var Blip: TXmlElement;
  if not TXmlChildren.TryGet(FillElement.Inner, ElementBlip, Blip) then
    Exit;

  var Picture: TPowerPointPicture;
  const HasPicture = (Assigned(Part) and Part.TryReadPicture(Blip.Attribute(AttributeEmbed), Picture));
  if not HasPicture then
    Exit;

  Result.Kind := TPowerPointFillKind.Picture;
  Result.Picture := Picture;

  var Duotone: TXmlElement;
  if not TXmlChildren.TryGet(Blip.Inner, ElementDuotone, Duotone) then
    Exit;

  const DuotoneColors = TXmlChildren.All(Duotone.Inner);
  if Length(DuotoneColors) < 2 then
    Exit;

  var Dark, Light: string;
  var Alpha: Double;
  const HasBoth = (FColors.TryResolveElement(DuotoneColors[0], PlaceholderColor, Dark, Alpha) and
                   FColors.TryResolveElement(DuotoneColors[1], PlaceholderColor, Light, Alpha));
  if HasBoth then
  begin
    Result.DuotoneDark := Dark;
    Result.DuotoneLight := Light;
    Result.Color := Dark;
  end;
end;

function TPowerPointFillReader.ReadPattern(const FillElement: TXmlElement; const PlaceholderColor: string): TPowerPointFill;
begin
  Result := TPowerPointFill.None;

  var Foreground: TXmlElement;
  if not TXmlChildren.TryGet(FillElement.Inner, ElementForeground, Foreground) then
    Exit;

  var Color: string;
  var Alpha: Double;
  if FColors.TryResolve(Foreground.Inner, PlaceholderColor, Color, Alpha) then
    Result := TPowerPointFill.Solid(Color, Alpha);
end;

function TPowerPointFillReader.TryReadLine(const PropertiesXml: string; out Line: TPowerPointLine; const PlaceholderColor: string): Boolean;
begin
  var LineElement: TXmlElement;
  if not TXmlChildren.TryGet(PropertiesXml, ElementLine, LineElement) then
    Exit(False);

  var Fill: TPowerPointFill;
  if not TryReadFill(LineElement.Inner, nil, Fill, PlaceholderColor) then
    Exit(False);

  const IsVisible = (Fill.Kind in [TPowerPointFillKind.Solid, TPowerPointFillKind.Gradient]);
  if not IsVisible then
  begin
    Line := TPowerPointLine.None;
    Exit(True);
  end;

  const Width = StrToInt64Def(LineElement.Attribute(AttributeWidth), DefaultLineWidth);
  Line := TPowerPointLine.Create(Fill.Color, Width);
  Result := True;
end;

function TPowerPointFillReader.TryReadFillReference(const ReferenceElement: TXmlElement; out Fill: TPowerPointFill): Boolean;
begin
  const Index = StrToIntDef(ReferenceElement.Attribute(AttributeIndex), NoStyleIndex);
  if Index = NoStyleIndex then
  begin
    Fill := TPowerPointFill.None;
    Exit(True);
  end;

  var Style: TXmlElement;
  const HasStyle = (Assigned(FColors.Theme) and FColors.Theme.TryGetFillStyle(Index, Style));
  if not HasStyle then
    Exit(False);

  const ThemePart = FColors.Theme.Part;
  Result := TryReadFillElement(Style, ThemePart, ReferenceColor(ReferenceElement), Fill);
end;

function TPowerPointFillReader.TryReadLineReference(const ReferenceElement: TXmlElement; out Line: TPowerPointLine): Boolean;
begin
  const Index = StrToIntDef(ReferenceElement.Attribute(AttributeIndex), NoStyleIndex);
  if Index = NoStyleIndex then
  begin
    Line := TPowerPointLine.None;
    Exit(True);
  end;

  var Style: TXmlElement;
  const HasStyle = (Assigned(FColors.Theme) and FColors.Theme.TryGetLineStyle(Index, Style));
  if not HasStyle then
    Exit(False);

  var Fill: TPowerPointFill;
  if not TryReadFill(Style.Inner, nil, Fill, ReferenceColor(ReferenceElement)) then
    Exit(False);

  const IsVisible = (Fill.Kind in [TPowerPointFillKind.Solid, TPowerPointFillKind.Gradient]);
  if IsVisible then
    Line := TPowerPointLine.Create(Fill.Color, StrToInt64Def(Style.Attribute(AttributeWidth), DefaultLineWidth))
  else
    Line := TPowerPointLine.None;
  Result := True;
end;

function TPowerPointFillReader.TryReadBackground(const BackgroundXml: string; const Part: TPowerPointPart;
                                                 out Fill: TPowerPointFill): Boolean;
begin
  var Properties: TXmlElement;
  if TXmlChildren.TryGet(BackgroundXml, ElementBackgroundProperties, Properties) then
    Exit(TryReadFill(Properties.Inner, Part, Fill));

  var Reference: TXmlElement;
  if TXmlChildren.TryGet(BackgroundXml, ElementBackgroundReference, Reference) then
    Exit(TryReadFillReference(Reference, Fill));

  Result := False;
end;

function TPowerPointFillReader.ReferenceColor(const ReferenceElement: TXmlElement): string;
begin
  var Color: string;
  if FColors.TryResolve(ReferenceElement.Inner, Color) then
    Result := Color
  else
    Result := '';
end;

end.
