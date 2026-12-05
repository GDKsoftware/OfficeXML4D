unit Office4D.PowerPoint.Layouts;

interface

uses
  Office4D.Xml,
  Office4D.PowerPoint.Parts,
  Office4D.PowerPoint.Theme;

type
  {$SCOPEDENUMS ON}
  /// <summary>
  /// Which master text style (p:txStyles) a placeholder's text starts from.
  /// </summary>
  TPowerPointTextStyleKind = (Title, Body, Other);
  {$SCOPEDENUMS OFF}

  /// <summary>
  /// The p:ph of a shape: its type (obj when the file states none) and its
  /// index (idx), which is how a slide placeholder finds the layout
  /// placeholder it inherits from.
  /// </summary>
  TPowerPointPlaceholderKey = record
  public
    PlaceholderType: string;
    Index: Integer;
    HasIndex: Boolean;

    class function TryRead(const ShapeXml: string; out Key: TPowerPointPlaceholderKey): Boolean; static;

    /// <summary>
    /// The type a master states for the placeholders of this kind: a
    /// centred title is a title there, and subtitles and content
    /// placeholders take their place from the body.
    /// </summary>
    function MasterType: string;
    function TextStyleKind: TPowerPointTextStyleKind;
  end;

  /// <summary>
  /// A slide layout or slide master: the part, its shape tree with the
  /// placeholders that slides inherit from, its background and whether
  /// master graphics show through.
  /// </summary>
  TPowerPointTemplate = class
  private
    FPart: TPowerPointPart;
    FShapeTreeXml: string;
    FShapes: TArray<TXmlElement>;
    FBackgroundXml: string;
    FHasBackground: Boolean;
    FShowMasterShapes: Boolean;
    FColorMapTag: string;
  public
    /// <summary>
    /// Takes ownership of Part.
    /// </summary>
    constructor Create(const Part: TPowerPointPart; const ColorMapElementName: string);
    destructor Destroy; override;

    /// <summary>
    /// The placeholder shape with index Index.
    /// </summary>
    function TryFindByIndex(const Index: Integer; out Shape: TXmlElement): Boolean;

    /// <summary>
    /// The first placeholder shape of type PlaceholderType.
    /// </summary>
    function TryFindByType(const PlaceholderType: string; out Shape: TXmlElement): Boolean;

    property Part: TPowerPointPart read FPart;
    property ShapeTreeXml: string read FShapeTreeXml;
    property BackgroundXml: string read FBackgroundXml;
    property HasBackground: Boolean read FHasBackground;

    /// <summary>
    /// False when the part hides the master's graphics (showMasterSp="0").
    /// </summary>
    property ShowMasterShapes: Boolean read FShowMasterShapes;

    /// <summary>
    /// The p:clrMap tag of a master, the a:overrideClrMapping tag of a layout
    /// that overrides it, or empty.
    /// </summary>
    property ColorMapTag: string read FColorMapTag;
  end;

  /// <summary>
  /// A slide master with its theme and the text styles (p:txStyles) that
  /// title, body and other text start from.
  /// </summary>
  TPowerPointMaster = class(TPowerPointTemplate)
  private
    FTheme: TPowerPointTheme;
    FTitleStyleXml: string;
    FBodyStyleXml: string;
    FOtherStyleXml: string;
  public
    /// <summary>
    /// Takes ownership of Part and Theme.
    /// </summary>
    constructor Create(const Part: TPowerPointPart; const Theme: TPowerPointTheme);
    destructor Destroy; override;

    function TextStyleXml(const Kind: TPowerPointTextStyleKind): string;

    property Theme: TPowerPointTheme read FTheme;
  end;

  TPowerPointLayout = class(TPowerPointTemplate)
  private
    FMaster: TPowerPointMaster;
  public
    /// <summary>
    /// Takes ownership of Part; Master stays owned by the caller.
    /// </summary>
    constructor Create(const Part: TPowerPointPart; const Master: TPowerPointMaster);

    property Master: TPowerPointMaster read FMaster;
  end;

implementation

uses
  System.SysUtils,
  Office4D.PowerPoint.XmlChildren;

const
  ElementCommonSlideData = 'p:cSld';
  ElementShapeTree = 'p:spTree';
  ElementBackground = 'p:bg';
  ElementPlaceholder = 'p:ph';
  ElementTextStyles = 'p:txStyles';
  ElementTitleStyle = 'p:titleStyle';
  ElementBodyStyle = 'p:bodyStyle';
  ElementOtherStyle = 'p:otherStyle';
  ElementColorMap = 'p:clrMap';
  ElementColorMapOverride = 'p:clrMapOvr';
  ElementOverrideColorMapping = 'a:overrideClrMapping';

  AttributeType = 'type';
  AttributeIndex = 'idx';
  AttributeShowMasterShapes = 'showMasterSp';

  TypeObject = 'obj';
  TypeTitle = 'title';
  TypeCenteredTitle = 'ctrTitle';
  TypeBody = 'body';
  TypeDate = 'dt';
  TypeFooter = 'ftr';
  TypeSlideNumber = 'sldNum';
  TypeHeader = 'hdr';

{ TPowerPointPlaceholderKey }

class function TPowerPointPlaceholderKey.TryRead(const ShapeXml: string; out Key: TPowerPointPlaceholderKey): Boolean;
begin
  var Placeholder: TXmlElement;
  if not TXml.TryFindElement(ShapeXml, ElementPlaceholder, Placeholder) then
    Exit(False);

  Key.PlaceholderType := Placeholder.Attribute(AttributeType);
  if Key.PlaceholderType.IsEmpty then
    Key.PlaceholderType := TypeObject;

  var IndexText: string;
  Key.HasIndex := TXml.TryGetAttribute(Placeholder.OpenTag, AttributeIndex, IndexText);
  Key.Index := StrToIntDef(IndexText, 0);
  Result := True;
end;

function TPowerPointPlaceholderKey.MasterType: string;
begin
  case TextStyleKind of
    TPowerPointTextStyleKind.Title : Result := TypeTitle;
    TPowerPointTextStyleKind.Body  : Result := TypeBody;
    TPowerPointTextStyleKind.Other : Result := PlaceholderType;
  else
    raise ENotSupportedException.CreateFmt('Unsupported text style kind: %d', [Ord(TextStyleKind)]);
  end;
end;

function TPowerPointPlaceholderKey.TextStyleKind: TPowerPointTextStyleKind;
begin
  const IsTitle = ((PlaceholderType = TypeTitle) or (PlaceholderType = TypeCenteredTitle));
  if IsTitle then
    Exit(TPowerPointTextStyleKind.Title);

  const IsOther = ((PlaceholderType = TypeDate) or (PlaceholderType = TypeFooter) or
                   (PlaceholderType = TypeSlideNumber) or (PlaceholderType = TypeHeader));
  if IsOther then
    Exit(TPowerPointTextStyleKind.Other);

  Result := TPowerPointTextStyleKind.Body;
end;

{ TPowerPointTemplate }

constructor TPowerPointTemplate.Create(const Part: TPowerPointPart; const ColorMapElementName: string);
begin
  inherited Create;
  FPart := Part;

  var Root := Default(TXmlElement);
  for var Child in TXmlChildren.All(Part.Xml) do
    Root := Child;
  const Content = Root.Inner;

  FShowMasterShapes := TXml.BooleanOf(Root.Attribute(AttributeShowMasterShapes), True);

  var CommonData: TXmlElement;
  if TXmlChildren.TryGet(Content, ElementCommonSlideData, CommonData) then
  begin
    var ShapeTree: TXmlElement;
    if TXmlChildren.TryGet(CommonData.Inner, ElementShapeTree, ShapeTree) then
    begin
      FShapeTreeXml := ShapeTree.Inner;
      FShapes := TXmlChildren.All(ShapeTree.Inner);
    end;

    var Background: TXmlElement;
    FHasBackground := TXmlChildren.TryGet(CommonData.Inner, ElementBackground, Background);
    if FHasBackground then
      FBackgroundXml := Background.Inner;
  end;

  var ColorMap: TXmlElement;
  if ColorMapElementName = ElementColorMap then
  begin
    if TXmlChildren.TryGet(Content, ElementColorMap, ColorMap) then
      FColorMapTag := ColorMap.OpenTag;
  end
  else
  begin
    var Override: TXmlElement;
    const HasOverride = (TXmlChildren.TryGet(Content, ElementColorMapOverride, ColorMap) and
                         TXmlChildren.TryGet(ColorMap.Inner, ElementOverrideColorMapping, Override));
    if HasOverride then
      FColorMapTag := Override.OpenTag;
  end;
end;

destructor TPowerPointTemplate.Destroy;
begin
  FPart.Free;
  inherited;
end;

function TPowerPointTemplate.TryFindByIndex(const Index: Integer; out Shape: TXmlElement): Boolean;
begin
  for var Candidate in FShapes do
  begin
    var Key: TPowerPointPlaceholderKey;
    const IsMatch = (TPowerPointPlaceholderKey.TryRead(Candidate.Inner, Key) and Key.HasIndex and (Key.Index = Index));
    if IsMatch then
    begin
      Shape := Candidate;
      Exit(True);
    end;
  end;
  Result := False;
end;

function TPowerPointTemplate.TryFindByType(const PlaceholderType: string; out Shape: TXmlElement): Boolean;
begin
  for var Candidate in FShapes do
  begin
    var Key: TPowerPointPlaceholderKey;
    const IsMatch = (TPowerPointPlaceholderKey.TryRead(Candidate.Inner, Key) and (Key.PlaceholderType = PlaceholderType));
    if IsMatch then
    begin
      Shape := Candidate;
      Exit(True);
    end;
  end;
  Result := False;
end;

{ TPowerPointMaster }

constructor TPowerPointMaster.Create(const Part: TPowerPointPart; const Theme: TPowerPointTheme);
begin
  inherited Create(Part, ElementColorMap);
  FTheme := Theme;

  var TextStyles: TXmlElement;
  if not TXml.TryFindElement(Part.Xml, ElementTextStyles, TextStyles) then
    Exit;

  var Style: TXmlElement;
  if TXmlChildren.TryGet(TextStyles.Inner, ElementTitleStyle, Style) then
    FTitleStyleXml := Style.Inner;
  if TXmlChildren.TryGet(TextStyles.Inner, ElementBodyStyle, Style) then
    FBodyStyleXml := Style.Inner;
  if TXmlChildren.TryGet(TextStyles.Inner, ElementOtherStyle, Style) then
    FOtherStyleXml := Style.Inner;
end;

destructor TPowerPointMaster.Destroy;
begin
  FTheme.Free;
  inherited;
end;

function TPowerPointMaster.TextStyleXml(const Kind: TPowerPointTextStyleKind): string;
begin
  case Kind of
    TPowerPointTextStyleKind.Title : Result := FTitleStyleXml;
    TPowerPointTextStyleKind.Body  : Result := FBodyStyleXml;
    TPowerPointTextStyleKind.Other : Result := FOtherStyleXml;
  else
    raise ENotSupportedException.CreateFmt('Unsupported text style kind: %d', [Ord(Kind)]);
  end;
end;

{ TPowerPointLayout }

constructor TPowerPointLayout.Create(const Part: TPowerPointPart; const Master: TPowerPointMaster);
begin
  inherited Create(Part, ElementColorMapOverride);
  FMaster := Master;
end;

end.
