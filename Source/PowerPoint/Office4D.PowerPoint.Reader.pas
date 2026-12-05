unit Office4D.PowerPoint.Reader;

interface

uses
  System.Generics.Collections,
  Office4D.PowerPoint,
  Office4D.Package,
  Office4D.Relationships,
  Office4D.PowerPoint.Model,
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
  /// Fills a TPowerPointContent from an opened .pptx package. Slides are read
  /// in the order the sldIdLst of presentation.xml states, not in part-name
  /// order. Per slide it reads the title and body text, every shape in the
  /// order of the shape tree, and the speaker notes; for the presentation the
  /// slide size and the sections.
  /// </summary>
  TPowerPointReader = class
  private
    FPackage: TOXMLPackage;
    FContent: TPowerPointContent;
    FSlidePath: string;
    FSlideRels: TRelationships;

    procedure ReadSlideSize(const PresentationXml: string);
    procedure ReadSections(const PresentationXml: string; const SlideIndexes: TDictionary<string, Integer>);
    procedure ReadSection(const SectionXml, Name, Prefix: string; const SlideIndexes: TDictionary<string, Integer>);
    procedure ParseSlide(const SlidePath: string);
    procedure ParseSlideXml(const Slide: TPowerPointSlide; const Xml: string);
    function IsTitleShape(const ShapeXml: string): Boolean;
    function TextOf(const Xml: string): string;
    class function WithLineBreaksAsRuns(const ParagraphXml: string): string; static;
    procedure ReadParagraph(const Xml: string; const Paragraph: IPowerPointParagraph);
    procedure ApplyRunProperties(const Run: IPowerPointRun; const RunProperties: TXmlElement);

    procedure ReadShapes(const Slide: TPowerPointSlide; const ContainerXml: string; const Transform: TPowerPointGroupTransform);
    function ShapeElements(const ContainerXml: string): TArray<TXmlElement>;
    procedure ReadGroup(const Slide: TPowerPointSlide; const GroupXml: string; const Parent: TPowerPointGroupTransform);
    function CreateShape(const ShapeXml: string; const Kind: TPowerPointShapeKind): TPowerPointShape;
    procedure ApplyBounds(const Shape: TPowerPointShape; const TransformXml: string; const Transform: TPowerPointGroupTransform);
    procedure ReadTextShape(const Shape: TPowerPointShape; const ShapeXml: string);
    procedure ReadPicture(const Shape: TPowerPointShape; const ShapeXml: string);
    function ReadTable(const TableXml: string): IPowerPointTable;
    function TryGetRelatedPart(const RelationshipId: string; out PartPath: string): Boolean;
    function TryGetRelatedPartOfType(const RelTypeSuffix: string; out PartPath: string): Boolean;
    procedure ReadNotes(const Slide: TPowerPointSlide);
    class function ElementName(const Element: TXmlElement): string; static;
    class function ReadPair(const Xml, ElementName, XName, YName: string): TPowerPointEmuPair; static;
  public
    constructor Create(const Package: TOXMLPackage; const Content: TPowerPointContent);

    procedure ParsePackage;
  end;

implementation

uses
  System.SysUtils,
  System.IOUtils,
  System.Generics.Defaults,
  Office4D.Metadata,
  Office4D.Types;

const
  ElementSlideId = 'p:sldId';
  ElementSlideSize = 'p:sldSz';
  ElementShapeTree = 'p:spTree';
  ElementShape = 'p:sp';
  ElementPicture = 'p:pic';
  ElementGraphicFrame = 'p:graphicFrame';
  ElementConnector = 'p:cxnSp';
  ElementGroup = 'p:grpSp';
  ElementGroupProperties = 'p:grpSpPr';
  ElementShapeProperties = 'p:spPr';
  ElementFrameTransform = 'p:xfrm';
  ElementTransform = 'a:xfrm';
  ElementOffset = 'a:off';
  ElementExtent = 'a:ext';
  ElementChildOffset = 'a:chOff';
  ElementChildExtent = 'a:chExt';
  ElementNonVisualProperties = 'p:cNvPr';
  ElementPlaceholder = 'p:ph';
  ElementTextBody = 'p:txBody';
  ElementBlip = 'a:blip';
  ElementTable = 'a:tbl';
  ElementTableRow = 'a:tr';
  ElementTableCell = 'a:tc';
  ElementParagraph = 'a:p';
  ElementParagraphProperties = 'a:pPr';
  ElementRun = 'a:r';
  ElementRunProperties = 'a:rPr';
  ElementText = 'a:t';
  ElementLineBreak = 'a:br';
  LineBreakRunXml = '<a:r><a:t>' + sLineBreak + '</a:t></a:r>';
  ElementOutline = 'a:ln';
  ElementSolidFill = 'a:solidFill';
  ElementRgbColor = 'a:srgbClr';
  ElementLatinFont = 'a:latin';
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

  PowerPoint2010Ns = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  RelTypeSuffixNotesSlide = '/notesSlide';

  ShapeElementNames: array[0..3] of string = (ElementShape, ElementPicture, ElementGraphicFrame, ElementConnector);

  PlaceholderTitle = 'title';
  PlaceholderCenteredTitle = 'ctrTitle';
  PlaceholderBody = 'body';
  PlaceholderDefaultType = 'obj';
  NoPlaceholderIndex = -1;
  UnderlineSingle = 'sng';
  HundredthsPerPoint = 100;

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

{ TPowerPointReader }

constructor TPowerPointReader.Create(const Package: TOXMLPackage; const Content: TPowerPointContent);
begin
  inherited Create;
  FPackage := Package;
  FContent := Content;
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

  FSlidePath := SlidePath;
  FSlideRels := TRelationships.Create;
  try
    const RelsPath = TRelationships.RelationshipsPartOf(SlidePath);
    if FPackage.PartExists(RelsPath) then
      FSlideRels.LoadFromXml(FPackage.GetPartContent(RelsPath));

    ParseSlideXml(Slide, FPackage.GetPartContent(SlidePath));
    ReadNotes(Slide);
  finally
    FreeAndNil(FSlideRels);
  end;
end;

procedure TPowerPointReader.ParseSlideXml(const Slide: TPowerPointSlide; const Xml: string);
begin
  const SlideInterface: IPowerPointSlide = Slide;

  // A slide states shapes it cannot render everywhere twice, once per
  // mc:AlternateContent branch. Only the branch a consumer should read is kept,
  // so the shapes below are the shapes of the slide, each of them once.
  const SlideXml = TXml.ReduceAlternateContent(Xml);

  for var Shape in TXml.FindElements(SlideXml, ElementShape) do
  begin
    if IsTitleShape(Shape.Inner) then
    begin
      SlideInterface.Title := TextOf(Shape.Inner);
    end
    else
    begin
      for var Paragraph in TXml.FindElements(Shape.Inner, ElementParagraph) do
      begin
        ReadParagraph(Paragraph.Inner, Slide.AddParagraph);
      end;
    end;
  end;

  var ShapeTree: TXmlElement;
  if TXml.TryFindElement(SlideXml, ElementShapeTree, ShapeTree) then
    ReadShapes(Slide, ShapeTree.Inner, TPowerPointGroupTransform.Identity);
end;

function TPowerPointReader.IsTitleShape(const ShapeXml: string): Boolean;
begin
  var Placeholder: TXmlElement;
  if not TXml.TryFindElement(ShapeXml, ElementPlaceholder, Placeholder) then
    Exit(False);

  const PlaceholderType = Placeholder.Attribute(AttributeType);
  Result := (PlaceholderType = PlaceholderTitle) or (PlaceholderType = PlaceholderCenteredTitle);
end;

function TPowerPointReader.TextOf(const Xml: string): string;
begin
  Result := '';
  const TextXml = WithLineBreaksAsRuns(Xml);
  for var TextElement in TXml.FindElements(TextXml, ElementText) do
  begin
    const Text = TXml.Unescape(TextElement.Inner);
    Result := Result + Text;
  end;
end;

procedure TPowerPointReader.ReadParagraph(const Xml: string; const Paragraph: IPowerPointParagraph);
begin
  Paragraph.Bullet := (Pos('<a:buChar', Xml) > 0) or (Pos('<a:buAutoNum', Xml) > 0);

  var ParagraphProperties: TXmlElement;
  if TXml.TryFindElement(Xml, ElementParagraphProperties, ParagraphProperties) then
    Paragraph.IndentLevel := StrToIntDef(ParagraphProperties.Attribute('lvl'), 0);

  const RunsXml = WithLineBreaksAsRuns(Xml);
  for var RunElement in TXml.FindElements(RunsXml, ElementRun) do
  begin
    var Text: TXmlElement;
    if not TXml.TryFindElement(RunElement.Inner, ElementText, Text) then
      Continue;

    const Run = Paragraph.AddRun(TXml.Unescape(Text.Inner));

    var RunProperties: TXmlElement;
    if TXml.TryFindElement(RunElement.Inner, ElementRunProperties, RunProperties) then
      ApplyRunProperties(Run, RunProperties);
  end;
end;

class function TPowerPointReader.WithLineBreaksAsRuns(const ParagraphXml: string): string;
begin
  const LineBreaks = TXml.FindElements(ParagraphXml, ElementLineBreak);
  Result := TXml.ReplaceElements(ParagraphXml, LineBreaks,
    function(LineBreak: TXmlElement): string
    begin
      Result := LineBreakRunXml;
    end);
end;

procedure TPowerPointReader.ApplyRunProperties(const Run: IPowerPointRun; const RunProperties: TXmlElement);
begin
  Run.Bold := TXml.BooleanOf(RunProperties.Attribute('b'), False);
  Run.Italic := TXml.BooleanOf(RunProperties.Attribute('i'), False);
  Run.Underline := (RunProperties.Attribute('u') = UnderlineSingle);

  var Size: string;
  if TXml.TryGetAttribute(RunProperties.OpenTag, 'sz', Size) then
    Run.FontSize := StrToIntDef(Size, 0) div HundredthsPerPoint;

  // An outline (a:ln) carries a solidFill of its own, which is not the text colour.
  const Outlines = TXml.FindElements(RunProperties.Inner, ElementOutline);
  const TextProperties = TXml.RemoveElements(RunProperties.Inner, Outlines);

  var Fill: TXmlElement;
  var Color: TXmlElement;
  const HasRgbColor = (TXml.TryFindElement(TextProperties, ElementSolidFill, Fill) and
                       TXml.TryFindElement(Fill.Inner, ElementRgbColor, Color));
  if HasRgbColor then
    Run.FontColor := Color.Attribute('val');

  var LatinFont: TXmlElement;
  if TXml.TryFindElement(TextProperties, ElementLatinFont, LatinFont) then
    Run.FontName := LatinFont.Attribute('typeface');
end;

procedure TPowerPointReader.ReadShapes(const Slide: TPowerPointSlide; const ContainerXml: string;
                                       const Transform: TPowerPointGroupTransform);
begin
  for var Element in ShapeElements(ContainerXml) do
  begin
    const Name = ElementName(Element);

    if Name = ElementGroup then
    begin
      ReadGroup(Slide, Element.Inner, Transform);
    end
    else if Name = ElementShape then
    begin
      const Shape = CreateShape(Element.Inner, TPowerPointShapeKind.Text);
      Slide.AddShape(Shape);
      ApplyBounds(Shape, Element.Inner, Transform);
      ReadTextShape(Shape, Element.Inner);
    end
    else if Name = ElementPicture then
    begin
      const Shape = CreateShape(Element.Inner, TPowerPointShapeKind.Picture);
      Slide.AddShape(Shape);
      ApplyBounds(Shape, Element.Inner, Transform);
      ReadPicture(Shape, Element.Inner);
    end
    else if Name = ElementGraphicFrame then
    begin
      var Table: TXmlElement;
      const IsTable = TXml.TryFindElement(Element.Inner, ElementTable, Table);
      var Kind := TPowerPointShapeKind.Other;
      if IsTable then
        Kind := TPowerPointShapeKind.Table;

      const Shape = CreateShape(Element.Inner, Kind);
      Slide.AddShape(Shape);
      ApplyBounds(Shape, Element.Inner, Transform);
      if IsTable then
        Shape.SetTable(ReadTable(Table.Inner));
    end
    else
    begin
      const Shape = CreateShape(Element.Inner, TPowerPointShapeKind.Other);
      Slide.AddShape(Shape);
      ApplyBounds(Shape, Element.Inner, Transform);
    end;
  end;
end;

// The shapes that are direct children of a shape tree or group, in the
// order they appear. A shape inside a nested group is the group's business.
function TPowerPointReader.ShapeElements(const ContainerXml: string): TArray<TXmlElement>;
begin
  const Groups = TXml.FindElements(ContainerXml, ElementGroup);

  var Elements := TList<TXmlElement>.Create;
  try
    Elements.AddRange(Groups);

    for var Kind in ShapeElementNames do
    begin
      for var Element in TXml.FindElements(ContainerXml, Kind) do
      begin
        var IsInGroup := False;
        for var Group in Groups do
        begin
          if (Element.StartPos > Group.StartPos) and (Element.EndPos <= Group.EndPos) then
            IsInGroup := True;
        end;

        if not IsInGroup then
          Elements.Add(Element);
      end;
    end;

    Elements.Sort(TComparer<TXmlElement>.Construct(
      function(const Left, Right: TXmlElement): Integer
      begin
        Result := Left.StartPos - Right.StartPos;
      end));

    Result := Elements.ToArray;
  finally
    Elements.Free;
  end;
end;

procedure TPowerPointReader.ReadGroup(const Slide: TPowerPointSlide; const GroupXml: string;
                                      const Parent: TPowerPointGroupTransform);
begin
  var Transform := Parent;

  var Properties: TXmlElement;
  var Xfrm: TXmlElement;
  const HasTransform = (TXml.TryFindElement(GroupXml, ElementGroupProperties, Properties) and
                        TXml.TryFindElement(Properties.Inner, ElementTransform, Xfrm));
  if HasTransform then
  begin
    const Offset = ReadPair(Xfrm.Inner, ElementOffset, AttributeX, AttributeY);
    const Extent = ReadPair(Xfrm.Inner, ElementExtent, AttributeWidth, AttributeHeight);
    const ChildOffset = ReadPair(Xfrm.Inner, ElementChildOffset, AttributeX, AttributeY);
    const ChildExtent = ReadPair(Xfrm.Inner, ElementChildExtent, AttributeWidth, AttributeHeight);
    Transform := Parent.Compose(Offset, Extent, ChildOffset, ChildExtent);
  end;

  ReadShapes(Slide, GroupXml, Transform);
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
procedure TPowerPointReader.ApplyBounds(const Shape: TPowerPointShape; const TransformXml: string;
                                        const Transform: TPowerPointGroupTransform);
begin
  var Xfrm: TXmlElement;
  var Properties: TXmlElement;
  const HasFrameTransform = TXml.TryFindElement(TransformXml, ElementFrameTransform, Xfrm);
  const HasShapeTransform = ((not HasFrameTransform) and
                             TXml.TryFindElement(TransformXml, ElementShapeProperties, Properties) and
                             TXml.TryFindElement(Properties.Inner, ElementTransform, Xfrm));
  if not (HasFrameTransform or HasShapeTransform) then
    Exit;

  const Offset = ReadPair(Xfrm.Inner, ElementOffset, AttributeX, AttributeY);
  const Extent = ReadPair(Xfrm.Inner, ElementExtent, AttributeWidth, AttributeHeight);
  const Bounds = TPowerPointBounds.Create(Offset.X, Offset.Y, Extent.X, Extent.Y);
  Shape.SetBounds(Transform.Map(Bounds));
end;

procedure TPowerPointReader.ReadTextShape(const Shape: TPowerPointShape; const ShapeXml: string);
begin
  var TextBody: TXmlElement;
  if not TXml.TryFindElement(ShapeXml, ElementTextBody, TextBody) then
    Exit;

  for var Paragraph in TXml.FindElements(TextBody.Inner, ElementParagraph) do
    ReadParagraph(Paragraph.Inner, Shape.AddParagraph);
end;

procedure TPowerPointReader.ReadPicture(const Shape: TPowerPointShape; const ShapeXml: string);
begin
  var Blip: TXmlElement;
  if not TXml.TryFindElement(ShapeXml, ElementBlip, Blip) then
    Exit;

  var PicturePath: string;
  if not TryGetRelatedPart(Blip.Attribute(AttributeEmbed), PicturePath) then
    Exit;

  const FileExtension = TPath.GetExtension(PicturePath);
  const Extension = FileExtension.TrimLeft(['.']).ToLower;
  Shape.SetPicture(TPowerPointPicture.Create(FPackage.GetPartBytes(PicturePath), Extension));
end;

function TPowerPointReader.ReadTable(const TableXml: string): IPowerPointTable;
begin
  const Rows = TXml.FindElements(TableXml, ElementTableRow);

  var ColumnCount := 0;
  for var Row in Rows do
  begin
    const CellCount = Length(TXml.FindElements(Row.Inner, ElementTableCell));
    if CellCount > ColumnCount then
      ColumnCount := CellCount;
  end;

  const Table = TPowerPointTable.Create(Length(Rows), ColumnCount);
  Result := Table;

  for var RowIndex := 0 to High(Rows) do
  begin
    const Cells = TXml.FindElements(Rows[RowIndex].Inner, ElementTableCell);
    for var ColumnIndex := 0 to High(Cells) do
    begin
      var Lines := TList<string>.Create;
      try
        for var Paragraph in TXml.FindElements(Cells[ColumnIndex].Inner, ElementParagraph) do
        begin
          const Line = TextOf(Paragraph.Inner);
          if not Line.IsEmpty then
            Lines.Add(Line);
        end;

        Table.SetCellText(RowIndex, ColumnIndex, string.Join(sLineBreak, Lines.ToArray));
      finally
        Lines.Free;
      end;
    end;
  end;
end;

function TPowerPointReader.TryGetRelatedPart(const RelationshipId: string; out PartPath: string): Boolean;
begin
  var Relationship: TRelationship;
  const IsKnown = ((not RelationshipId.IsEmpty) and FSlideRels.TryGetById(RelationshipId, Relationship));
  if not IsKnown then
    Exit(False);

  PartPath := TRelationships.ResolveTarget(FSlidePath, Relationship.Target);
  Result := FPackage.PartExists(PartPath);
end;

function TPowerPointReader.TryGetRelatedPartOfType(const RelTypeSuffix: string; out PartPath: string): Boolean;
begin
  for var Relationship in FSlideRels.Relationships do
  begin
    if Relationship.RelType.EndsWith(RelTypeSuffix) then
    begin
      PartPath := TRelationships.ResolveTarget(FSlidePath, Relationship.Target);
      Exit(FPackage.PartExists(PartPath));
    end;
  end;

  Result := False;
end;

// The speaker notes are the body placeholder of the slide's notes page; the
// other shapes there are the slide image, the slide number and the like.
procedure TPowerPointReader.ReadNotes(const Slide: TPowerPointSlide);
begin
  var NotesPath: string;
  if not TryGetRelatedPartOfType(RelTypeSuffixNotesSlide, NotesPath) then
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
        Lines.Add(TextOf(Paragraph.Inner));
    end;

    Slide.SetNotes(string.Join(sLineBreak, Lines.ToArray).Trim);
  finally
    Lines.Free;
  end;
end;

class function TPowerPointReader.ElementName(const Element: TXmlElement): string;
begin
  var NameEnd := 2;
  const Tag = Element.OpenTag;
  while (NameEnd <= Tag.Length) and not CharInSet(Tag[NameEnd], [' ', '>', '/', #9, #10, #13]) do
    Inc(NameEnd);

  Result := Copy(Tag, 2, NameEnd - 2);
end;

class function TPowerPointReader.ReadPair(const Xml, ElementName, XName, YName: string): TPowerPointEmuPair;
begin
  Result.X := 0;
  Result.Y := 0;

  var Element: TXmlElement;
  if TXml.TryFindElement(Xml, ElementName, Element) then
  begin
    Result.X := StrToInt64Def(Element.Attribute(XName), 0);
    Result.Y := StrToInt64Def(Element.Attribute(YName), 0);
  end;
end;

end.
