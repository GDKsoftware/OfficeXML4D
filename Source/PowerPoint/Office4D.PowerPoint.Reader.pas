unit Office4D.PowerPoint.Reader;

interface

uses
  System.Generics.Collections,
  Office4D.PowerPoint,
  Office4D.Package,
  Office4D.Relationships,
  Office4D.PowerPoint.Model,
  Office4D.PowerPoint.Parts,
  Office4D.PowerPoint.Layouts,
  Office4D.PowerPoint.Colors,
  Office4D.PowerPoint.Fills,
  Office4D.PowerPoint.TextStyles,
  Office4D.PowerPoint.Paragraphs,
  Office4D.Xml;

type
  /// <summary>
  /// Two EMU values read from one element: a:off and a:chOff (x, y) or
  /// a:ext and a:chExt (cx, cy).
  /// </summary>
  TPowerPointEmuPair = record
  public
    X: Int64;
    Y: Int64;
  end;

  /// <summary>
  /// Maps the child coordinates of a group to slide coordinates. A group
  /// states where it sits (off, ext) and the coordinate space of its
  /// children (chOff, chExt); nested groups compose.
  /// </summary>
  TPowerPointGroupTransform = record
  private
    FOriginX: Double;
    FOriginY: Double;
    FChildOriginX: Double;
    FChildOriginY: Double;
    FScaleX: Double;
    FScaleY: Double;
  public
    class function Identity: TPowerPointGroupTransform; static;

    function Compose(const Offset, Extent, ChildOffset, ChildExtent: TPowerPointEmuPair): TPowerPointGroupTransform;
    function Map(const Bounds: TPowerPointBounds): TPowerPointBounds;
  end;

  /// <summary>
  /// One element of a shape's inheritance chain: the shape on the slide, or
  /// the layout or master placeholder it inherits from, with the part that
  /// element belongs to (whose relationships resolve its pictures).
  /// </summary>
  TPowerPointShapeLayer = record
  public
    Xml: string;
    Part: TPowerPointPart;

    class function Create(const Xml: string; const Part: TPowerPointPart): TPowerPointShapeLayer; static;
  end;

  /// <summary>
  /// Fills a TPowerPointContent from an opened .pptx package. Slides are read
  /// in the order the sldIdLst of presentation.xml states, not in part-name
  /// order. Per slide it reads the title and body text, every shape in the
  /// order of the shape tree, and the speaker notes; for the presentation the
  /// slide size and the sections.
  ///
  /// Every shape is also resolved through its slide layout, slide master and
  /// theme: a placeholder takes its position from the layout or master
  /// placeholder it matches (by idx, else by type), text takes its size,
  /// colour, font, alignment and bullets from the list styles and the master
  /// text styles, scheme colours go through the colour map and the theme, and
  /// the slide gets the background of the first of slide, layout and master
  /// that states one, plus the master and layout graphics behind its shapes.
  /// </summary>
  TPowerPointReader = class
  private
    FPackage: TOXMLPackage;
    FContent: TPowerPointContent;
    FMasters: TObjectDictionary<string, TPowerPointMaster>;
    FLayouts: TObjectDictionary<string, TPowerPointLayout>;
    FDefaultTextStyleXml: string;
    FTableStylesXml: string;

    FSlide: TPowerPointSlide;
    FPart: TPowerPointPart;
    FLayout: TPowerPointLayout;
    FMaster: TPowerPointMaster;
    FIsReadingTemplate: Boolean;
    FColors: TPowerPointColorResolver;
    FFills: TPowerPointFillReader;
    FTextStyles: TPowerPointTextStyleResolver;
    FParagraphs: TPowerPointParagraphReader;

    procedure ReadSlideSize(const PresentationXml: string);
    procedure ReadPresentationStyles(const PresentationXml, PresentationPath: string; const PresentationRels: TRelationships);
    procedure ReadSections(const PresentationXml: string; const SlideIndexes: TDictionary<string, Integer>);
    procedure ReadSection(const SectionXml, Name, Prefix: string; const SlideIndexes: TDictionary<string, Integer>);

    procedure ParseSlide(const SlidePath: string);
    function LayoutOf(const SlidePart: TPowerPointPart): TPowerPointLayout;
    function MasterOf(const LayoutPart: TPowerPointPart): TPowerPointMaster;
    procedure CreateResolvers(const SlideRoot: TXmlElement);
    procedure FreeResolvers;
    procedure ParseSlideXml(const Slide: TPowerPointSlide; const SlideXml: string);
    function IsTitleShape(const ShapeXml: string): Boolean;
    procedure ReadBackground(const SlideRoot: TXmlElement; const SlidePart: TPowerPointPart);
    procedure ReadInheritedShapes(const SlideRoot: TXmlElement; const SlidePart: TPowerPointPart);

    procedure ReadShapes(const ContainerXml: string; const Transform: TPowerPointGroupTransform);
    procedure ReadShapeElement(const Element: TXmlElement; const Transform: TPowerPointGroupTransform);
    function IsHidden(const Element: TXmlElement): Boolean;
    procedure ReadGroup(const GroupXml: string; const Parent: TPowerPointGroupTransform);
    procedure ReadTextShape(const ShapeXml: string; const Transform: TPowerPointGroupTransform);
    procedure ReadPictureShape(const ShapeXml: string; const Transform: TPowerPointGroupTransform);
    procedure ReadGraphicFrame(const FrameXml: string; const Transform: TPowerPointGroupTransform);
    procedure ReadConnector(const ShapeXml: string; const Transform: TPowerPointGroupTransform);
    procedure AddShape(const Shape: TPowerPointShape);
    function CreateShape(const ShapeXml: string; const Kind: TPowerPointShapeKind): TPowerPointShape;
    procedure ApplyBounds(const Shape: TPowerPointShape; const ShapeXml: string; const Transform: TPowerPointGroupTransform);
    function TryGetTransform(const ShapeXml: string; out Xfrm: TXmlElement): Boolean;

    function ShapeLayers(const ShapeXml: string): TArray<TPowerPointShapeLayer>;
    function TryFindLayoutPlaceholder(const Key: TPowerPointPlaceholderKey; out Shape: TXmlElement): Boolean;
    procedure ApplyInheritedBounds(const Shape: TPowerPointShape; const Layers: TArray<TPowerPointShapeLayer>);
    function ShapeFormat(const Layers: TArray<TPowerPointShapeLayer>): TPowerPointShapeFormat;
    procedure ApplyFillAndLine(const Layers: TArray<TPowerPointShapeLayer>; var Target: TPowerPointShapeFormat);
    procedure ApplyTransformFlags(const Layers: TArray<TPowerPointShapeLayer>; var Target: TPowerPointShapeFormat);
    procedure ApplyBodyProperties(const Layers: TArray<TPowerPointShapeLayer>; var Target: TPowerPointShapeFormat);
    procedure ApplyCrop(const ShapeXml: string; var Target: TPowerPointShapeFormat);
    procedure ReadText(const Shape: TPowerPointShape; const Layers: TArray<TPowerPointShapeLayer>);
    function LevelElements(const Layers: TArray<TPowerPointShapeLayer>; const Level: Integer): TArray<TXmlElement>;
    function BaseLevelElements(const Level: Integer): TArray<TXmlElement>;
    function TableLevelElements(const Level: Integer): TArray<TXmlElement>;
    function FontReferenceLevel(const ShapeXml: string; out Level: TXmlElement): Boolean;
    procedure ReadPicture(const Shape: TPowerPointShape; const ShapeXml: string);
    procedure ReadNotes(const Slide: TPowerPointSlide);

    class function ReadPair(const Xml, ElementName, XName, YName: string): TPowerPointEmuPair; static;
    class function RootOf(const PartXml: string): TXmlElement; static;
    class function RawXml(const Element: TXmlElement): string; static;
  public
    constructor Create(const Package: TOXMLPackage; const Content: TPowerPointContent);
    destructor Destroy; override;

    procedure ParsePackage;
  end;

implementation

uses
  System.SysUtils,
  Office4D.Metadata,
  Office4D.Types,
  Office4D.PowerPoint.Theme,
  Office4D.PowerPoint.Tables,
  Office4D.PowerPoint.XmlChildren;

const
  ElementSlideId = 'p:sldId';
  ElementSlideSize = 'p:sldSz';
  ElementDefaultTextStyle = 'p:defaultTextStyle';
  ElementCommonSlideData = 'p:cSld';
  ElementShapeTree = 'p:spTree';
  ElementBackground = 'p:bg';
  ElementColorMapOverride = 'p:clrMapOvr';
  ElementOverrideColorMapping = 'a:overrideClrMapping';
  ElementShape = 'p:sp';
  ElementPicture = 'p:pic';
  ElementGraphicFrame = 'p:graphicFrame';
  ElementConnector = 'p:cxnSp';
  ElementGroup = 'p:grpSp';
  ElementGroupProperties = 'p:grpSpPr';
  ElementShapeProperties = 'p:spPr';
  ElementShapeStyle = 'p:style';
  ElementFrameTransform = 'p:xfrm';
  ElementTransform = 'a:xfrm';
  ElementOffset = 'a:off';
  ElementExtent = 'a:ext';
  ElementChildOffset = 'a:chOff';
  ElementChildExtent = 'a:chExt';
  ElementNonVisualProperties = 'p:cNvPr';
  ElementPlaceholder = 'p:ph';
  ElementTextBody = 'p:txBody';
  ElementBodyProperties = 'a:bodyPr';
  ElementListStyle = 'a:lstStyle';
  ElementPresetGeometry = 'a:prstGeom';
  ElementCustomGeometry = 'a:custGeom';
  ElementFillReference = 'a:fillRef';
  ElementLineReference = 'a:lnRef';
  ElementFontReference = 'a:fontRef';
  ElementNormalAutofit = 'a:normAutofit';
  ElementNoAutofit = 'a:noAutofit';
  ElementShapeAutofit = 'a:spAutoFit';
  ElementPictureFill = 'p:blipFill';
  ElementSourceRectangle = 'a:srcRect';
  ElementGraphicData = 'a:graphicData';
  ElementBlip = 'a:blip';
  ElementTable = 'a:tbl';
  ElementParagraph = 'a:p';
  ElementSection = 'section';
  ElementSectionSlideId = 'sldId';

  AttributeRelationshipId = 'r:id';
  AttributeEmbed = 'r:embed';
  AttributeId = 'id';
  AttributeName = 'name';
  AttributeType = 'type';
  AttributeIndex = 'idx';
  AttributeX = 'x';
  AttributeY = 'y';
  AttributeWidth = 'cx';
  AttributeHeight = 'cy';
  AttributeRotation = 'rot';
  AttributeFlipHorizontal = 'flipH';
  AttributeFlipVertical = 'flipV';
  AttributePreset = 'prst';
  AttributeAnchor = 'anchor';
  AttributeInsetLeft = 'lIns';
  AttributeInsetTop = 'tIns';
  AttributeInsetRight = 'rIns';
  AttributeInsetBottom = 'bIns';
  AttributeWrap = 'wrap';
  AttributeFontScale = 'fontScale';
  AttributeLineSpacingReduction = 'lnSpcReduction';
  AttributeShowMasterShapes = 'showMasterSp';
  AttributeHidden = 'hidden';
  AttributeUri = 'uri';
  AttributeLeft = 'l';
  AttributeTop = 't';
  AttributeRight = 'r';
  AttributeBottom = 'b';

  PowerPoint2010Ns = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  RelTypeSuffixNotesSlide = '/notesSlide';
  RelTypeSuffixSlideLayout = '/slideLayout';
  RelTypeSuffixSlideMaster = '/slideMaster';
  RelTypeSuffixTheme = '/theme';
  RelTypeSuffixTableStyles = '/tableStyles';
  GraphicUriChart = '/chart';
  GraphicUriChartEx = 'chartex';
  GraphicUriDiagram = '/diagram';

  PlaceholderTitle = 'title';
  PlaceholderCenteredTitle = 'ctrTitle';
  PlaceholderBody = 'body';
  PlaceholderDefaultType = 'obj';
  NoPlaceholderIndex = -1;
  GeometryCustom = 'custom';
  AnchorMiddle = 'ctr';
  AnchorBottom = 'b';
  WrapNone = 'none';
  MinorFontReference = 'minor';
  MinorFontTypeface = '+mn-lt';
  MajorFontTypeface = '+mj-lt';
  SchemeBackgroundXml = '<a:schemeClr val="bg1"/>';
  WhiteColor = 'FFFFFF';
  FontReferenceLevelOpenTag = '<a:lvl1pPr>';
  FontReferenceRunFormat = '<a:defRPr><a:solidFill>%s</a:solidFill><a:latin typeface="%s"/></a:defRPr>';
  FontReferenceTypefaceFormat = '<a:defRPr><a:latin typeface="%s"/></a:defRPr>';

  PercentScale = 100000;
  AngleScale = 60000;

{ TPowerPointGroupTransform }

class function TPowerPointGroupTransform.Identity: TPowerPointGroupTransform;
begin
  Result.FOriginX := 0;
  Result.FOriginY := 0;
  Result.FChildOriginX := 0;
  Result.FChildOriginY := 0;
  Result.FScaleX := 1;
  Result.FScaleY := 1;
end;

function TPowerPointGroupTransform.Compose(const Offset, Extent, ChildOffset, ChildExtent: TPowerPointEmuPair): TPowerPointGroupTransform;
begin
  Result.FOriginX := FOriginX + (Offset.X - FChildOriginX) * FScaleX;
  Result.FOriginY := FOriginY + (Offset.Y - FChildOriginY) * FScaleY;
  Result.FChildOriginX := ChildOffset.X;
  Result.FChildOriginY := ChildOffset.Y;

  Result.FScaleX := FScaleX;
  if ChildExtent.X > 0 then
    Result.FScaleX := FScaleX * (Extent.X / ChildExtent.X);

  Result.FScaleY := FScaleY;
  if ChildExtent.Y > 0 then
    Result.FScaleY := FScaleY * (Extent.Y / ChildExtent.Y);
end;

function TPowerPointGroupTransform.Map(const Bounds: TPowerPointBounds): TPowerPointBounds;
begin
  Result := TPowerPointBounds.Create(Round(FOriginX + (Bounds.X - FChildOriginX) * FScaleX),
                                     Round(FOriginY + (Bounds.Y - FChildOriginY) * FScaleY),
                                     Round(Bounds.Width * FScaleX),
                                     Round(Bounds.Height * FScaleY));
end;

{ TPowerPointShapeLayer }

class function TPowerPointShapeLayer.Create(const Xml: string; const Part: TPowerPointPart): TPowerPointShapeLayer;
begin
  Result.Xml := Xml;
  Result.Part := Part;
end;

{ TPowerPointReader }

constructor TPowerPointReader.Create(const Package: TOXMLPackage; const Content: TPowerPointContent);
begin
  inherited Create;
  FPackage := Package;
  FContent := Content;
  FMasters := TObjectDictionary<string, TPowerPointMaster>.Create([doOwnsValues]);
  FLayouts := TObjectDictionary<string, TPowerPointLayout>.Create([doOwnsValues]);
end;

destructor TPowerPointReader.Destroy;
begin
  FLayouts.Free;
  FMasters.Free;
  inherited;
end;

procedure TPowerPointReader.ParsePackage;
begin
  var RootRelsXml := FPackage.GetPartContent(PartRootRels);
  var RootRels := TRelationships.Create;
  try
    RootRels.LoadFromXml(RootRelsXml);
    const PresentationTarget = RootRels.GetTargetByType(RelTypeOfficeDocument);
    if PresentationTarget = '' then
      Exit;

    const PresentationPath = TRelationships.ResolveTarget('', PresentationTarget);
    const PresentationXml = FPackage.GetPartContent(PresentationPath);
    ReadSlideSize(PresentationXml);

    const RelsPath = TRelationships.RelationshipsPartOf(PresentationPath);
    if not FPackage.PartExists(RelsPath) then
      Exit;

    var PresRels := TRelationships.Create;
    var SlideIndexes := TDictionary<string, Integer>.Create;
    try
      PresRels.LoadFromXml(FPackage.GetPartContent(RelsPath));
      ReadPresentationStyles(PresentationXml, PresentationPath, PresRels);

      // Slides are ordered by the sldIdLst in presentation.xml, not by part name.
      for var SlideId in TXml.FindElements(PresentationXml, ElementSlideId) do
      begin
        const RelId = SlideId.Attribute(AttributeRelationshipId);
        if RelId.IsEmpty then
          Continue;

        const SlideRelationship = PresRels.GetById(RelId);
        const SlidePath = TRelationships.ResolveTarget(PresentationPath, SlideRelationship.Target);
        SlideIndexes.AddOrSetValue(SlideId.Attribute(AttributeId), FContent.Slides.Count);
        ParseSlide(SlidePath);
      end;

      ReadSections(PresentationXml, SlideIndexes);
    finally
      SlideIndexes.Free;
      PresRels.Free;
    end;
  finally
    RootRels.Free;
  end;

  FContent.Metadata := TMetadataParser.ParsePackage(FPackage);
end;

procedure TPowerPointReader.ReadSlideSize(const PresentationXml: string);
begin
  var SlideSize: TXmlElement;
  if not TXml.TryFindElement(PresentationXml, ElementSlideSize, SlideSize) then
    Exit;

  const Width = StrToInt64Def(SlideSize.Attribute(AttributeWidth), 0);
  const Height = StrToInt64Def(SlideSize.Attribute(AttributeHeight), 0);
  const IsValidSize = ((Width > 0) and (Height > 0));
  if IsValidSize then
    FContent.SlideSize := TPowerPointSlideSize.Create(Width, Height);
end;

// The text of shapes that are no placeholder starts from the presentation's
// default text style; tables take their look from the table styles part.
procedure TPowerPointReader.ReadPresentationStyles(const PresentationXml, PresentationPath: string;
                                                   const PresentationRels: TRelationships);
begin
  var DefaultTextStyle: TXmlElement;
  if TXml.TryFindElement(PresentationXml, ElementDefaultTextStyle, DefaultTextStyle) then
    FDefaultTextStyleXml := DefaultTextStyle.Inner;

  for var Relationship in PresentationRels.Relationships do
  begin
    if not Relationship.RelType.EndsWith(RelTypeSuffixTableStyles) then
      Continue;

    const TableStylesPath = TRelationships.ResolveTarget(PresentationPath, Relationship.Target);
    if FPackage.PartExists(TableStylesPath) then
      FTableStylesXml := FPackage.GetPartContent(TableStylesPath);
  end;
end;

// Sections live in an extension list under the PowerPoint 2010 namespace
// (p14:sectionLst). They list slides by their sldId id, not by position.
procedure TPowerPointReader.ReadSections(const PresentationXml: string;
                                         const SlideIndexes: TDictionary<string, Integer>);
begin
  const Prefix = TXml.PrefixOf(PresentationXml, PowerPoint2010Ns);
  if Prefix.IsEmpty then
    Exit;

  for var Section in TXml.FindElements(PresentationXml, Prefix + ElementSection) do
    ReadSection(Section.Inner, Section.Attribute(AttributeName), Prefix, SlideIndexes);
end;

procedure TPowerPointReader.ReadSection(const SectionXml, Name, Prefix: string;
                                        const SlideIndexes: TDictionary<string, Integer>);
begin
  var FirstSlideIndex := -1;
  var SlideCount := 0;

  for var SlideId in TXml.FindElements(SectionXml, Prefix + ElementSectionSlideId) do
  begin
    var SlideIndex: Integer;
    if not SlideIndexes.TryGetValue(SlideId.Attribute(AttributeId), SlideIndex) then
      Continue;

    Inc(SlideCount);
    const IsFirst = ((FirstSlideIndex < 0) or (SlideIndex < FirstSlideIndex));
    if IsFirst then
      FirstSlideIndex := SlideIndex;
  end;

  FContent.Sections.Add(TPowerPointSection.Create(Name, FirstSlideIndex, SlideCount));
end;

procedure TPowerPointReader.ParseSlide(const SlidePath: string);
begin
  const Slide = TPowerPointSlide.Create;
  FContent.Slides.Add(Slide);
  FSlide := Slide;

  const SlidePart = TPowerPointPart.Create(FPackage, SlidePath);
  try
    FPart := SlidePart;
    FLayout := LayoutOf(SlidePart);
    FMaster := nil;
    if Assigned(FLayout) then
      FMaster := FLayout.Master;

    const SlideRoot = RootOf(SlidePart.Xml);
    CreateResolvers(SlideRoot);
    try
      ParseSlideXml(Slide, SlidePart.Xml);
      ReadBackground(SlideRoot, SlidePart);
      ReadInheritedShapes(SlideRoot, SlidePart);
      ReadNotes(Slide);
    finally
      FreeResolvers;
    end;
  finally
    FPart := nil;
    FLayout := nil;
    FMaster := nil;
    FSlide := nil;
    SlidePart.Free;
  end;
end;

function TPowerPointReader.LayoutOf(const SlidePart: TPowerPointPart): TPowerPointLayout;
begin
  var LayoutPath: string;
  if not SlidePart.TryGetRelatedPathOfType(RelTypeSuffixSlideLayout, LayoutPath) then
    Exit(nil);

  if FLayouts.TryGetValue(LayoutPath, Result) then
    Exit;

  const LayoutPart = TPowerPointPart.Create(FPackage, LayoutPath);
  Result := TPowerPointLayout.Create(LayoutPart, MasterOf(LayoutPart));
  FLayouts.Add(LayoutPath, Result);
end;

function TPowerPointReader.MasterOf(const LayoutPart: TPowerPointPart): TPowerPointMaster;
begin
  var MasterPath: string;
  if not LayoutPart.TryGetRelatedPathOfType(RelTypeSuffixSlideMaster, MasterPath) then
    Exit(nil);

  if FMasters.TryGetValue(MasterPath, Result) then
    Exit;

  const MasterPart = TPowerPointPart.Create(FPackage, MasterPath);
  var ThemePart: TPowerPointPart := nil;
  var ThemePath: string;
  if MasterPart.TryGetRelatedPathOfType(RelTypeSuffixTheme, ThemePath) then
    ThemePart := TPowerPointPart.Create(FPackage, ThemePath);

  Result := TPowerPointMaster.Create(MasterPart, TPowerPointTheme.Create(ThemePart));
  FMasters.Add(MasterPath, Result);
end;

// The colour map is the master's, overridden by the layout and then by the
// slide when they state their own (a:overrideClrMapping).
procedure TPowerPointReader.CreateResolvers(const SlideRoot: TXmlElement);
begin
  var Theme: TPowerPointTheme := nil;
  if Assigned(FMaster) then
    Theme := FMaster.Theme;

  FColors := TPowerPointColorResolver.Create(Theme);
  if Assigned(FMaster) then
    FColors.ApplyColorMap(FMaster.ColorMapTag);
  if Assigned(FLayout) then
    FColors.ApplyColorMap(FLayout.ColorMapTag);

  var Override: TXmlElement;
  if TXmlChildren.TryGetPath(SlideRoot.Inner, [ElementColorMapOverride, ElementOverrideColorMapping], Override) then
    FColors.ApplyColorMap(Override.OpenTag);

  FFills := TPowerPointFillReader.Create(FColors);
  FTextStyles := TPowerPointTextStyleResolver.Create(FColors);
  FParagraphs := TPowerPointParagraphReader.Create(FTextStyles);
end;

procedure TPowerPointReader.FreeResolvers;
begin
  FreeAndNil(FParagraphs);
  FreeAndNil(FTextStyles);
  FreeAndNil(FFills);
  FreeAndNil(FColors);
end;

procedure TPowerPointReader.ParseSlideXml(const Slide: TPowerPointSlide; const SlideXml: string);
begin
  const SlideInterface: IPowerPointSlide = Slide;

  for var Shape in TXml.FindElements(SlideXml, ElementShape) do
  begin
    if IsTitleShape(Shape.Inner) then
    begin
      SlideInterface.Title := TPowerPointParagraphReader.TextOf(Shape.Inner);
    end
    else
    begin
      for var Paragraph in TXml.FindElements(Shape.Inner, ElementParagraph) do
      begin
        FParagraphs.Read(Paragraph.Inner, Slide.AddParagraph);
      end;
    end;
  end;

  var ShapeTree: TXmlElement;
  if TXml.TryFindElement(SlideXml, ElementShapeTree, ShapeTree) then
    ReadShapes(ShapeTree.Inner, TPowerPointGroupTransform.Identity);
end;

function TPowerPointReader.IsTitleShape(const ShapeXml: string): Boolean;
begin
  var Placeholder: TXmlElement;
  if not TXml.TryFindElement(ShapeXml, ElementPlaceholder, Placeholder) then
    Exit(False);

  const PlaceholderType = Placeholder.Attribute(AttributeType);
  Result := (PlaceholderType = PlaceholderTitle) or (PlaceholderType = PlaceholderCenteredTitle);
end;

// The first of slide, layout and master that states a background gives it;
// without any, the slide shows bg1.
procedure TPowerPointReader.ReadBackground(const SlideRoot: TXmlElement; const SlidePart: TPowerPointPart);
begin
  var Background: TPowerPointFill;

  var SlideBackground: TXmlElement;
  if TXmlChildren.TryGetPath(SlideRoot.Inner, [ElementCommonSlideData, ElementBackground], SlideBackground) then
  begin
    if FFills.TryReadBackground(SlideBackground.Inner, SlidePart, Background) then
    begin
      FSlide.SetBackground(Background);
      Exit;
    end;
  end;

  const HasLayoutBackground = (Assigned(FLayout) and FLayout.HasBackground and
                               FFills.TryReadBackground(FLayout.BackgroundXml, FLayout.Part, Background));
  if HasLayoutBackground then
  begin
    FSlide.SetBackground(Background);
    Exit;
  end;

  const HasMasterBackground = (Assigned(FMaster) and FMaster.HasBackground and
                               FFills.TryReadBackground(FMaster.BackgroundXml, FMaster.Part, Background));
  if HasMasterBackground then
  begin
    FSlide.SetBackground(Background);
    Exit;
  end;

  var Color: string;
  if FColors.TryResolve(SchemeBackgroundXml, Color) then
    FSlide.SetBackground(TPowerPointFill.Solid(Color))
  else
    FSlide.SetBackground(TPowerPointFill.Solid(WhiteColor));
end;

// The master's and the layout's own graphics show behind the slide unless
// the slide hides them, or, for the master's, the layout does.
procedure TPowerPointReader.ReadInheritedShapes(const SlideRoot: TXmlElement; const SlidePart: TPowerPointPart);
begin
  const SlideShowsMaster = TXml.BooleanOf(SlideRoot.Attribute(AttributeShowMasterShapes), True);
  if not SlideShowsMaster then
    Exit;

  FIsReadingTemplate := True;
  try
    const ShowsMasterShapes = (Assigned(FMaster) and ((not Assigned(FLayout)) or FLayout.ShowMasterShapes));
    if ShowsMasterShapes then
    begin
      FPart := FMaster.Part;
      ReadShapes(FMaster.ShapeTreeXml, TPowerPointGroupTransform.Identity);
    end;

    if Assigned(FLayout) then
    begin
      FPart := FLayout.Part;
      ReadShapes(FLayout.ShapeTreeXml, TPowerPointGroupTransform.Identity);
    end;
  finally
    FIsReadingTemplate := False;
    FPart := SlidePart;
  end;
end;

procedure TPowerPointReader.ReadShapes(const ContainerXml: string; const Transform: TPowerPointGroupTransform);
begin
  for var Element in TXmlChildren.All(ContainerXml) do
  begin
    var Key: TPowerPointPlaceholderKey;
    const IsTemplatePlaceholder = (FIsReadingTemplate and TPowerPointPlaceholderKey.TryRead(Element.Inner, Key));
    const IsSkipped = (IsTemplatePlaceholder or IsHidden(Element));
    if not IsSkipped then
      ReadShapeElement(Element, Transform);
  end;
end;

// A shape hidden in the selection pane states hidden="1" on its p:cNvPr,
// the first thing in its non-visual properties.
function TPowerPointReader.IsHidden(const Element: TXmlElement): Boolean;
begin
  const Children = TXmlChildren.All(Element.Inner);
  if Length(Children) = 0 then
    Exit(False);

  var Properties: TXmlElement;
  Result := (TXmlChildren.TryGet(Children[0].Inner, ElementNonVisualProperties, Properties) and
             TXml.BooleanOf(Properties.Attribute(AttributeHidden), False));
end;

procedure TPowerPointReader.ReadShapeElement(const Element: TXmlElement; const Transform: TPowerPointGroupTransform);
begin
  const Name = TXmlChildren.NameOf(Element);

  if Name = ElementGroup then
    ReadGroup(Element.Inner, Transform)
  else if Name = ElementShape then
    ReadTextShape(Element.Inner, Transform)
  else if Name = ElementPicture then
    ReadPictureShape(Element.Inner, Transform)
  else if Name = ElementGraphicFrame then
    ReadGraphicFrame(Element.Inner, Transform)
  else if Name = ElementConnector then
    ReadConnector(Element.Inner, Transform);
end;

procedure TPowerPointReader.ReadGroup(const GroupXml: string; const Parent: TPowerPointGroupTransform);
begin
  var Transform := Parent;

  var Xfrm: TXmlElement;
  if TXmlChildren.TryGetPath(GroupXml, [ElementGroupProperties, ElementTransform], Xfrm) then
  begin
    const Offset = ReadPair(Xfrm.Inner, ElementOffset, AttributeX, AttributeY);
    const Extent = ReadPair(Xfrm.Inner, ElementExtent, AttributeWidth, AttributeHeight);
    const ChildOffset = ReadPair(Xfrm.Inner, ElementChildOffset, AttributeX, AttributeY);
    const ChildExtent = ReadPair(Xfrm.Inner, ElementChildExtent, AttributeWidth, AttributeHeight);
    Transform := Parent.Compose(Offset, Extent, ChildOffset, ChildExtent);
  end;

  ReadShapes(GroupXml, Transform);
end;

procedure TPowerPointReader.ReadTextShape(const ShapeXml: string; const Transform: TPowerPointGroupTransform);
begin
  const Shape = CreateShape(ShapeXml, TPowerPointShapeKind.Text);
  AddShape(Shape);
  ApplyBounds(Shape, ShapeXml, Transform);

  const Layers = ShapeLayers(ShapeXml);
  ApplyInheritedBounds(Shape, Layers);
  Shape.SetFormat(ShapeFormat(Layers));
  ReadText(Shape, Layers);
end;

procedure TPowerPointReader.ReadPictureShape(const ShapeXml: string; const Transform: TPowerPointGroupTransform);
begin
  const Shape = CreateShape(ShapeXml, TPowerPointShapeKind.Picture);
  AddShape(Shape);
  ApplyBounds(Shape, ShapeXml, Transform);

  const Layers = ShapeLayers(ShapeXml);
  ApplyInheritedBounds(Shape, Layers);

  var Format := ShapeFormat(Layers);
  ApplyCrop(ShapeXml, Format);
  Shape.SetFormat(Format);
  ReadPicture(Shape, ShapeXml);
end;

// A graphic frame holds a table, a chart, a SmartArt diagram or another
// object; a:graphicData says which.
procedure TPowerPointReader.ReadGraphicFrame(const FrameXml: string; const Transform: TPowerPointGroupTransform);
begin
  var GraphicData: TXmlElement;
  var Uri := '';
  if TXml.TryFindElement(FrameXml, ElementGraphicData, GraphicData) then
    Uri := GraphicData.Attribute(AttributeUri);

  var Table: TXmlElement;
  const IsTable = TXml.TryFindElement(FrameXml, ElementTable, Table);

  var Kind := TPowerPointShapeKind.Other;
  if IsTable then
    Kind := TPowerPointShapeKind.Table
  else if Uri.EndsWith(GraphicUriChart) or Uri.Contains(GraphicUriChartEx) then
    Kind := TPowerPointShapeKind.Chart
  else if Uri.EndsWith(GraphicUriDiagram) then
    Kind := TPowerPointShapeKind.Diagram;

  const Shape = CreateShape(FrameXml, Kind);
  AddShape(Shape);
  ApplyBounds(Shape, FrameXml, Transform);

  const Layers = ShapeLayers(FrameXml);
  ApplyInheritedBounds(Shape, Layers);
  Shape.SetFormat(ShapeFormat(Layers));

  if not IsTable then
    Exit;

  var BaseLevels: TPowerPointLevelChain := TableLevelElements;
  const TableReader = TPowerPointTableReader.Create(FFills, FParagraphs, FTableStylesXml, BaseLevels, FPart);
  try
    Shape.SetTable(TableReader.Read(Table.Inner));
  finally
    TableReader.Free;
  end;
end;

procedure TPowerPointReader.ReadConnector(const ShapeXml: string; const Transform: TPowerPointGroupTransform);
begin
  const Shape = CreateShape(ShapeXml, TPowerPointShapeKind.Connector);
  AddShape(Shape);
  ApplyBounds(Shape, ShapeXml, Transform);
  Shape.SetFormat(ShapeFormat([TPowerPointShapeLayer.Create(ShapeXml, FPart)]));
end;

procedure TPowerPointReader.AddShape(const Shape: TPowerPointShape);
begin
  if FIsReadingTemplate then
    FSlide.AddInheritedShape(Shape)
  else
    FSlide.AddShape(Shape);
end;

function TPowerPointReader.CreateShape(const ShapeXml: string; const Kind: TPowerPointShapeKind): TPowerPointShape;
begin
  var Id := 0;
  var Name := '';
  var Properties: TXmlElement;
  if TXml.TryFindElement(ShapeXml, ElementNonVisualProperties, Properties) then
  begin
    Id := StrToIntDef(Properties.Attribute(AttributeId), 0);
    Name := Properties.Attribute(AttributeName);
  end;

  Result := TPowerPointShape.Create(Id, Name, Kind);

  var Placeholder: TXmlElement;
  if TXml.TryFindElement(ShapeXml, ElementPlaceholder, Placeholder) then
  begin
    var PlaceholderType := Placeholder.Attribute(AttributeType);
    if PlaceholderType.IsEmpty then
      PlaceholderType := PlaceholderDefaultType;

    const PlaceholderIndex = StrToIntDef(Placeholder.Attribute(AttributeIndex), 0);
    Result.SetPlaceholder(PlaceholderType, PlaceholderIndex);
  end
  else
  begin
    Result.SetPlaceholder('', NoPlaceholderIndex);
  end;
end;

// A graphic frame keeps its position in p:xfrm, every other shape in the
// a:xfrm of its shape properties. Without either, the shape has no geometry
// of its own.
procedure TPowerPointReader.ApplyBounds(const Shape: TPowerPointShape; const ShapeXml: string;
                                        const Transform: TPowerPointGroupTransform);
begin
  var Xfrm: TXmlElement;
  if not TryGetTransform(ShapeXml, Xfrm) then
    Exit;

  const Offset = ReadPair(Xfrm.Inner, ElementOffset, AttributeX, AttributeY);
  const Extent = ReadPair(Xfrm.Inner, ElementExtent, AttributeWidth, AttributeHeight);
  const Bounds = TPowerPointBounds.Create(Offset.X, Offset.Y, Extent.X, Extent.Y);
  Shape.SetBounds(Transform.Map(Bounds));
end;

function TPowerPointReader.TryGetTransform(const ShapeXml: string; out Xfrm: TXmlElement): Boolean;
begin
  Result := (TXmlChildren.TryGet(ShapeXml, ElementFrameTransform, Xfrm) or
             TXmlChildren.TryGetPath(ShapeXml, [ElementShapeProperties, ElementTransform], Xfrm));
end;

// The shape itself, then for a placeholder on a slide the layout
// placeholder it matches and the master placeholder that one matches.
function TPowerPointReader.ShapeLayers(const ShapeXml: string): TArray<TPowerPointShapeLayer>;
begin
  Result := [TPowerPointShapeLayer.Create(ShapeXml, FPart)];
  if FIsReadingTemplate then
    Exit;

  var Key: TPowerPointPlaceholderKey;
  if not TPowerPointPlaceholderKey.TryRead(ShapeXml, Key) then
    Exit;

  var MasterKey := Key;
  var LayoutShape: TXmlElement;
  if TryFindLayoutPlaceholder(Key, LayoutShape) then
  begin
    Result := Result + [TPowerPointShapeLayer.Create(LayoutShape.Inner, FLayout.Part)];

    var LayoutKey: TPowerPointPlaceholderKey;
    if TPowerPointPlaceholderKey.TryRead(LayoutShape.Inner, LayoutKey) then
      MasterKey := LayoutKey;
  end;

  var MasterShape: TXmlElement;
  const HasMasterShape = (Assigned(FMaster) and FMaster.TryFindByType(MasterKey.MasterType, MasterShape));
  if HasMasterShape then
    Result := Result + [TPowerPointShapeLayer.Create(MasterShape.Inner, FMaster.Part)];
end;

function TPowerPointReader.TryFindLayoutPlaceholder(const Key: TPowerPointPlaceholderKey; out Shape: TXmlElement): Boolean;
begin
  if not Assigned(FLayout) then
    Exit(False);

  const HasIndexMatch = (Key.HasIndex and FLayout.TryFindByIndex(Key.Index, Shape));
  if HasIndexMatch then
    Exit(True);

  Result := (FLayout.TryFindByType(Key.PlaceholderType, Shape) or
             FLayout.TryFindByType(Key.MasterType, Shape));
end;

procedure TPowerPointReader.ApplyInheritedBounds(const Shape: TPowerPointShape; const Layers: TArray<TPowerPointShapeLayer>);
begin
  var Xfrm: TXmlElement;
  const HasOwnGeometry = TryGetTransform(Layers[0].Xml, Xfrm);
  if HasOwnGeometry then
    Exit;

  for var Index := 1 to High(Layers) do
  begin
    if TryGetTransform(Layers[Index].Xml, Xfrm) then
    begin
      const Offset = ReadPair(Xfrm.Inner, ElementOffset, AttributeX, AttributeY);
      const Extent = ReadPair(Xfrm.Inner, ElementExtent, AttributeWidth, AttributeHeight);
      Shape.SetInheritedBounds(TPowerPointBounds.Create(Offset.X, Offset.Y, Extent.X, Extent.Y));
      Exit;
    end;
  end;
end;

function TPowerPointReader.ShapeFormat(const Layers: TArray<TPowerPointShapeLayer>): TPowerPointShapeFormat;
begin
  Result := TPowerPointShapeFormat.Default;

  for var Layer in Layers do
  begin
    var Geometry: TXmlElement;
    if TXmlChildren.TryGetPath(Layer.Xml, [ElementShapeProperties, ElementPresetGeometry], Geometry) then
    begin
      Result.Geometry := Geometry.Attribute(AttributePreset);
      Break;
    end;

    if TXmlChildren.TryGetPath(Layer.Xml, [ElementShapeProperties, ElementCustomGeometry], Geometry) then
    begin
      Result.Geometry := GeometryCustom;
      Break;
    end;
  end;

  ApplyFillAndLine(Layers, Result);
  ApplyTransformFlags(Layers, Result);
  ApplyBodyProperties(Layers, Result);
end;

// A fill or outline in p:spPr wins; without one the shape's p:style points
// into the theme's style matrix.
procedure TPowerPointReader.ApplyFillAndLine(const Layers: TArray<TPowerPointShapeLayer>; var Target: TPowerPointShapeFormat);
begin
  var HasFill := False;
  var HasLine := False;

  for var Layer in Layers do
  begin
    var Properties: TXmlElement;
    if not TXmlChildren.TryGet(Layer.Xml, ElementShapeProperties, Properties) then
      Continue;

    if not HasFill then
      HasFill := FFills.TryReadFill(Properties.Inner, Layer.Part, Target.Fill);
    if not HasLine then
      HasLine := FFills.TryReadLine(Properties.Inner, Target.Line);
  end;

  for var Layer in Layers do
  begin
    var Reference: TXmlElement;
    if (not HasFill) and TXmlChildren.TryGetPath(Layer.Xml, [ElementShapeStyle, ElementFillReference], Reference) then
      HasFill := FFills.TryReadFillReference(Reference, Target.Fill);
    if (not HasLine) and TXmlChildren.TryGetPath(Layer.Xml, [ElementShapeStyle, ElementLineReference], Reference) then
      HasLine := FFills.TryReadLineReference(Reference, Target.Line);
  end;
end;

procedure TPowerPointReader.ApplyTransformFlags(const Layers: TArray<TPowerPointShapeLayer>; var Target: TPowerPointShapeFormat);
begin
  for var Layer in Layers do
  begin
    var Xfrm: TXmlElement;
    if not TryGetTransform(Layer.Xml, Xfrm) then
      Continue;

    Target.Rotation := StrToInt64Def(Xfrm.Attribute(AttributeRotation), 0) / AngleScale;
    Target.FlipHorizontal := TXml.BooleanOf(Xfrm.Attribute(AttributeFlipHorizontal), False);
    Target.FlipVertical := TXml.BooleanOf(Xfrm.Attribute(AttributeFlipVertical), False);
    Exit;
  end;
end;

procedure TPowerPointReader.ApplyBodyProperties(const Layers: TArray<TPowerPointShapeLayer>; var Target: TPowerPointShapeFormat);
begin
  var Chain: TArray<TXmlElement> := [];
  for var Layer in Layers do
  begin
    var BodyProperties: TXmlElement;
    if TXmlChildren.TryGetPath(Layer.Xml, [ElementTextBody, ElementBodyProperties], BodyProperties) then
      Chain := Chain + [BodyProperties];
  end;

  var HasAnchor := False;
  var HasAutofit := False;
  var HasWrap := False;
  var InsetNames: TArray<string> := [AttributeInsetLeft, AttributeInsetTop, AttributeInsetRight, AttributeInsetBottom];
  var Insets: TArray<Int64> := [Target.InsetLeft, Target.InsetTop, Target.InsetRight, Target.InsetBottom];
  var InsetFound: TArray<Boolean>;
  SetLength(InsetFound, Length(InsetNames));

  for var BodyProperties in Chain do
  begin
    var Value: string;
    if (not HasAnchor) and TXml.TryGetAttribute(BodyProperties.OpenTag, AttributeAnchor, Value) then
    begin
      HasAnchor := True;
      if Value = AnchorMiddle then
        Target.Anchor := TPowerPointTextAnchor.Middle
      else if Value = AnchorBottom then
        Target.Anchor := TPowerPointTextAnchor.Bottom
      else
        Target.Anchor := TPowerPointTextAnchor.Top;
    end;

    for var Index := 0 to High(InsetNames) do
    begin
      if InsetFound[Index] or not TXml.TryGetAttribute(BodyProperties.OpenTag, InsetNames[Index], Value) then
        Continue;

      InsetFound[Index] := True;
      Insets[Index] := StrToInt64Def(Value, Insets[Index]);
    end;

    if (not HasWrap) and TXml.TryGetAttribute(BodyProperties.OpenTag, AttributeWrap, Value) then
    begin
      HasWrap := True;
      Target.WrapText := (Value <> WrapNone);
    end;

    if HasAutofit then
      Continue;

    var Autofit: TXmlElement;
    if TXmlChildren.TryGet(BodyProperties.Inner, ElementNormalAutofit, Autofit) then
    begin
      HasAutofit := True;
      Target.FontScale := StrToIntDef(Autofit.Attribute(AttributeFontScale), PercentScale) / PercentScale;
      Target.LineSpacingReduction := StrToIntDef(Autofit.Attribute(AttributeLineSpacingReduction), 0) / PercentScale;
    end
    else if TXmlChildren.TryGet(BodyProperties.Inner, ElementNoAutofit, Autofit) or
            TXmlChildren.TryGet(BodyProperties.Inner, ElementShapeAutofit, Autofit) then
    begin
      HasAutofit := True;
    end;
  end;

  Target.InsetLeft := Insets[0];
  Target.InsetTop := Insets[1];
  Target.InsetRight := Insets[2];
  Target.InsetBottom := Insets[3];
end;

procedure TPowerPointReader.ApplyCrop(const ShapeXml: string; var Target: TPowerPointShapeFormat);
begin
  var Crop: TXmlElement;
  if not TXmlChildren.TryGetPath(ShapeXml, [ElementPictureFill, ElementSourceRectangle], Crop) then
    Exit;

  Target.CropLeft := StrToIntDef(Crop.Attribute(AttributeLeft), 0) / PercentScale;
  Target.CropTop := StrToIntDef(Crop.Attribute(AttributeTop), 0) / PercentScale;
  Target.CropRight := StrToIntDef(Crop.Attribute(AttributeRight), 0) / PercentScale;
  Target.CropBottom := StrToIntDef(Crop.Attribute(AttributeBottom), 0) / PercentScale;
end;

procedure TPowerPointReader.ReadText(const Shape: TPowerPointShape; const Layers: TArray<TPowerPointShapeLayer>);
begin
  var TextBody: TXmlElement;
  if not TXmlChildren.TryGet(Layers[0].Xml, ElementTextBody, TextBody) then
    Exit;

  var LevelChain: TPowerPointLevelChain :=
    function(const Level: Integer): TArray<TXmlElement>
    begin
      Result := LevelElements(Layers, Level);
    end;

  for var Paragraph in TXmlChildren.Named(TextBody.Inner, ElementParagraph) do
    FParagraphs.Read(Paragraph.Inner, Shape.AddParagraph, LevelChain);
end;

// The level elements a paragraph of Level inherits from: the shape's list
// style, the colour and font its p:style gives text, then for a placeholder
// the layout and master placeholders' list styles and the master text style
// of its kind, and for any other shape the presentation's default text
// style and the master's other style.
function TPowerPointReader.LevelElements(const Layers: TArray<TPowerPointShapeLayer>; const Level: Integer): TArray<TXmlElement>;
begin
  Result := [];
  const LevelName = TPowerPointTextStyleResolver.LevelElementName(Level);

  for var Index := 0 to High(Layers) do
  begin
    var LevelElement: TXmlElement;
    if TXmlChildren.TryGetPath(Layers[Index].Xml, [ElementTextBody, ElementListStyle, LevelName], LevelElement) then
      Result := Result + [LevelElement];

    const IsOwnShape = (Index = 0);
    if IsOwnShape and FontReferenceLevel(Layers[Index].Xml, LevelElement) then
      Result := Result + [LevelElement];
  end;

  var Key: TPowerPointPlaceholderKey;
  const IsPlaceholder = ((not FIsReadingTemplate) and TPowerPointPlaceholderKey.TryRead(Layers[0].Xml, Key));
  if not IsPlaceholder then
  begin
    Result := Result + BaseLevelElements(Level);
    Exit;
  end;

  var StyleLevel: TXmlElement;
  const HasStyleLevel = (Assigned(FMaster) and
                         TXmlChildren.TryGet(FMaster.TextStyleXml(Key.TextStyleKind), LevelName, StyleLevel));
  if HasStyleLevel then
    Result := Result + [StyleLevel];
end;

function TPowerPointReader.BaseLevelElements(const Level: Integer): TArray<TXmlElement>;
begin
  Result := [];
  const LevelName = TPowerPointTextStyleResolver.LevelElementName(Level);

  var LevelElement: TXmlElement;
  if TXmlChildren.TryGet(FDefaultTextStyleXml, LevelName, LevelElement) then
    Result := Result + [LevelElement];

  const HasOtherStyle = (Assigned(FMaster) and
                         TXmlChildren.TryGet(FMaster.TextStyleXml(TPowerPointTextStyleKind.Other), LevelName, LevelElement));
  if HasOtherStyle then
    Result := Result + [LevelElement];
end;

// Table text starts from the master's other style; PowerPoint scales that
// style, and not the presentation's default text style, when the slide size
// changes.
function TPowerPointReader.TableLevelElements(const Level: Integer): TArray<TXmlElement>;
begin
  Result := [];
  const LevelName = TPowerPointTextStyleResolver.LevelElementName(Level);

  var LevelElement: TXmlElement;
  const HasOtherStyle = (Assigned(FMaster) and
                         TXmlChildren.TryGet(FMaster.TextStyleXml(TPowerPointTextStyleKind.Other), LevelName, LevelElement));
  if HasOtherStyle then
    Result := Result + [LevelElement];

  if TXmlChildren.TryGet(FDefaultTextStyleXml, LevelName, LevelElement) then
    Result := Result + [LevelElement];
end;

// A shape's p:style a:fontRef gives its text a colour and the major or minor
// font. It sits between the shape's own list style and what the shape
// inherits, so it is expressed as a level element of its own.
function TPowerPointReader.FontReferenceLevel(const ShapeXml: string; out Level: TXmlElement): Boolean;
begin
  var Reference: TXmlElement;
  if not TXmlChildren.TryGetPath(ShapeXml, [ElementShapeStyle, ElementFontReference], Reference) then
    Exit(False);

  var Typeface := MajorFontTypeface;
  if Reference.Attribute(AttributeIndex) = MinorFontReference then
    Typeface := MinorFontTypeface;

  const Colors = TXmlChildren.All(Reference.Inner);
  Level.StartPos := 0;
  Level.EndPos := 0;
  Level.OpenTag := FontReferenceLevelOpenTag;
  if Length(Colors) > 0 then
    Level.Inner := Format(FontReferenceRunFormat, [RawXml(Colors[0]), Typeface])
  else
    Level.Inner := Format(FontReferenceTypefaceFormat, [Typeface]);
  Result := True;
end;

procedure TPowerPointReader.ReadPicture(const Shape: TPowerPointShape; const ShapeXml: string);
begin
  var Blip: TXmlElement;
  if not TXml.TryFindElement(ShapeXml, ElementBlip, Blip) then
    Exit;

  var Picture: TPowerPointPicture;
  if FPart.TryReadPicture(Blip.Attribute(AttributeEmbed), Picture) then
    Shape.SetPicture(Picture);
end;

// The speaker notes are the body placeholder of the slide's notes page; the
// other shapes there are the slide image, the slide number and the like.
procedure TPowerPointReader.ReadNotes(const Slide: TPowerPointSlide);
begin
  var NotesPath: string;
  if not FPart.TryGetRelatedPathOfType(RelTypeSuffixNotesSlide, NotesPath) then
    Exit;

  const NotesXml = TXml.ReduceAlternateContent(FPackage.GetPartContent(NotesPath));

  var Lines := TList<string>.Create;
  try
    for var Shape in TXml.FindElements(NotesXml, ElementShape) do
    begin
      var Placeholder: TXmlElement;
      const IsNotesBody = (TXml.TryFindElement(Shape.Inner, ElementPlaceholder, Placeholder) and
                           (Placeholder.Attribute(AttributeType) = PlaceholderBody));
      if not IsNotesBody then
        Continue;

      for var Paragraph in TXml.FindElements(Shape.Inner, ElementParagraph) do
        Lines.Add(TPowerPointParagraphReader.TextOf(Paragraph.Inner));
    end;

    Slide.SetNotes(string.Join(sLineBreak, Lines.ToArray).Trim);
  finally
    Lines.Free;
  end;
end;

class function TPowerPointReader.ReadPair(const Xml, ElementName, XName, YName: string): TPowerPointEmuPair;
begin
  Result.X := 0;
  Result.Y := 0;

  var Element: TXmlElement;
  if TXmlChildren.TryGet(Xml, ElementName, Element) then
  begin
    Result.X := StrToInt64Def(Element.Attribute(XName), 0);
    Result.Y := StrToInt64Def(Element.Attribute(YName), 0);
  end;
end;

class function TPowerPointReader.RootOf(const PartXml: string): TXmlElement;
begin
  Result := Default(TXmlElement);
  for var Child in TXmlChildren.All(PartXml) do
    Result := Child;
end;

class function TPowerPointReader.RawXml(const Element: TXmlElement): string;
begin
  const IsSelfClosing = Element.OpenTag.EndsWith('/>');
  if IsSelfClosing then
    Exit(Element.OpenTag);

  Result := Format('%s%s</%s>', [Element.OpenTag, Element.Inner, TXmlChildren.NameOf(Element)]);
end;

end.
