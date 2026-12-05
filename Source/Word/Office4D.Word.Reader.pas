unit Office4D.Word.Reader;

interface

uses
  System.Generics.Collections,
  Office4D.Word,
  Office4D.Package,
  Office4D.Word.Model,
  Office4D.Word.Styles,
  Office4D.Word.Numbering,
  Office4D.Xml;

type
  /// <summary>
  /// Fills a TWordDocumentContent from an opened .docx package. Reading is
  /// structural: elements are located with TXml.FindElements, which knows about
  /// nesting, so a w:p inside a shape's text box is a paragraph of its own and
  /// not the end of the paragraph hosting the shape.
  ///
  /// The body is read in document order, paragraphs and tables alike. The
  /// paragraphs of a table cell make up the cell's text and are not
  /// paragraphs of the body.
  /// </summary>
  TWordDocumentReader = class
  private
    FPackage: TOXMLPackage;
    FContent: TWordDocumentContent;
    FHyperlinks: TDictionary<string, string>;
    FPartPaths: TDictionary<string, string>;
    FImageParts: TDictionary<string, string>;
    FStyles: TWordStyleSheet;
    FNumbering: TWordNumbering;
    FHasNumbering: Boolean;

    procedure ReadHeaderFooter;
    procedure ReadStyles;
    procedure ReadNumbering;
    procedure ReadDocument;
    procedure ReadMetadata;
    function TryGetPart(const Key, FallbackPath: string; out PartPath: string): Boolean;

    procedure ParseDocumentXml(const XmlContent: string);
    function BodyElements(const Xml: string): TArray<TXmlElement>;
    function IsWithin(const Element: TXmlElement; const Containers: TArray<TXmlElement>): Boolean;
    procedure ParseParagraphs(const Xml: string);
    procedure ParseParagraph(const ParagraphXml: string);
    function BuildParagraph(const ParagraphXml: string): TWordParagraph;
    procedure ApplyParagraphProperties(const Para: TWordParagraph; const ParagraphXml: string);
    class function CurrentParagraphProperties(const ParagraphXml: string): string; static;
    procedure ApplyListStyle(const Para: TWordParagraph; const NumId, ListLevel: Integer);
    procedure ParseTable(const TableXml: string);
    function CellText(const CellXml: string): string;
    procedure ParseParagraphContent(const Para: TWordParagraph; const ParagraphXml: string);
    procedure ParseHyperlink(const Para: TWordParagraph; const Hyperlink: TXmlElement);
    procedure ParseRun(const Para: TWordParagraph; const RunXml, Hyperlink: string);
    procedure ParseRunImages(const Para: TWordParagraph; const RunXml: string);
    function TryReadImage(const RelationshipId, RunXml: string; out Image: TWordImage): Boolean;
    procedure ParseDocumentRels(const XmlContent: string);
    procedure AddFirstPartPath(const Key, Target: string);
    procedure ParseHeaderFooterXml(const XmlContent: string; const Target: IWordHeaderFooter);
  public
    constructor Create(const Package: TOXMLPackage; const Content: TWordDocumentContent);
    destructor Destroy; override;

    procedure Read;
  end;

implementation

uses
  System.SysUtils,
  System.IOUtils,
  System.Generics.Defaults,
  System.RegularExpressions,
  Office4D.Metadata,
  Office4D.Relationships,
  Office4D.Types;

const
  PartDocument = 'word/document.xml';
  PartDocumentRels = 'word/_rels/document.xml.rels';
  PartStyles = 'word/styles.xml';
  PartNumbering = 'word/numbering.xml';
  KeyHeader = 'header';
  KeyFooter = 'footer';
  KeyStyles = 'styles';
  KeyNumbering = 'numbering';

  ElementParagraph = 'w:p';
  ElementTable = 'w:tbl';
  ElementTableRow = 'w:tr';
  ElementTableCell = 'w:tc';
  ElementRun = 'w:r';
  ElementHyperlink = 'w:hyperlink';
  ElementParagraphProperties = 'w:pPr';
  ElementParagraphStyle = 'w:pStyle';
  ElementParagraphPropertiesChange = 'w:pPrChange';
  ElementOutlineLevel = 'w:outlineLvl';
  ElementNumberingProperties = 'w:numPr';
  ElementNumId = 'w:numId';
  ElementListLevel = 'w:ilvl';
  ElementBlip = 'a:blip';
  ElementVmlImageData = 'v:imagedata';
  ElementExtent = 'wp:extent';
  AttributeVal = 'w:val';
  AttributeRelationshipId = 'r:id';
  AttributeEmbed = 'r:embed';
  AttributeExtentWidth = 'cx';
  AttributeExtentHeight = 'cy';

  RelTypeSuffixHyperlink = '/hyperlink';
  RelTypeSuffixHeader = '/header';
  RelTypeSuffixFooter = '/footer';
  RelTypeSuffixImage = '/image';
  RelTypeSuffixStyles = '/styles';
  RelTypeSuffixNumbering = '/numbering';

  /// Without a numbering part, numId 1 and 2 are read the way this library's
  /// writer defines them.
  LegacyBulletNumId = 1;
  LegacyNumberedNumId = 2;
  NoNumId = -1;
  NumIdNoList = 0;

  TextElementPattern = '<w:t(?:\s[^>]*)?>([^<]*)</w:t>';

  /// Matches a w:t element with its text, or a standalone w:br or w:tab, so the
  /// children of a run can be walked in document order.
  RunContentPattern = TextElementPattern + '|<w:t\s*/>|<w:br(?:\s[^>]*)?/?>|<w:tab(?:\s[^>]*)?/?>';

{ TWordDocumentReader }

constructor TWordDocumentReader.Create(const Package: TOXMLPackage; const Content: TWordDocumentContent);
begin
  inherited Create;
  FPackage := Package;
  FContent := Content;
  FHyperlinks := TDictionary<string, string>.Create;
  FPartPaths := TDictionary<string, string>.Create;
  FImageParts := TDictionary<string, string>.Create;
  FStyles := TWordStyleSheet.Create;
  FNumbering := TWordNumbering.Create;
end;

destructor TWordDocumentReader.Destroy;
begin
  FNumbering.Free;
  FStyles.Free;
  FImageParts.Free;
  FPartPaths.Free;
  FHyperlinks.Free;
  inherited;
end;

procedure TWordDocumentReader.Read;
begin
  if FPackage.PartExists(PartDocumentRels) then
  begin
    ParseDocumentRels(FPackage.GetPartContent(PartDocumentRels));
    ReadHeaderFooter;
  end;

  ReadStyles;
  ReadNumbering;
  ReadDocument;
  ReadMetadata;
end;

procedure TWordDocumentReader.ReadHeaderFooter;
begin
  var HeaderPath: string;
  if FPartPaths.TryGetValue(KeyHeader, HeaderPath) and FPackage.PartExists(HeaderPath) then
    ParseHeaderFooterXml(FPackage.GetPartContent(HeaderPath), FContent.Header);

  var FooterPath: string;
  if FPartPaths.TryGetValue(KeyFooter, FooterPath) and FPackage.PartExists(FooterPath) then
    ParseHeaderFooterXml(FPackage.GetPartContent(FooterPath), FContent.Footer);
end;

procedure TWordDocumentReader.ReadStyles;
begin
  var StylesPath: string;
  if TryGetPart(KeyStyles, PartStyles, StylesPath) then
    FStyles.LoadFromXml(FPackage.GetPartContent(StylesPath));
end;

procedure TWordDocumentReader.ReadNumbering;
begin
  var NumberingPath: string;
  FHasNumbering := TryGetPart(KeyNumbering, PartNumbering, NumberingPath);
  if FHasNumbering then
    FNumbering.LoadFromXml(FPackage.GetPartContent(NumberingPath));
end;

function TWordDocumentReader.TryGetPart(const Key, FallbackPath: string; out PartPath: string): Boolean;
begin
  if not FPartPaths.TryGetValue(Key, PartPath) then
    PartPath := FallbackPath;

  Result := FPackage.PartExists(PartPath);
end;

procedure TWordDocumentReader.ReadDocument;
begin
  var Rels := TRelationships.Create;
  try
    Rels.LoadFromXml(FPackage.GetPartContent(PartRootRels));
    const DocumentTarget = Rels.GetTargetByType(RelTypeOfficeDocument);
    if DocumentTarget.IsEmpty then
      Exit;

    const DocumentPath = TRelationships.ResolveTarget('', DocumentTarget);
    const DocumentXml = FPackage.GetPartContent(DocumentPath);
    ParseDocumentXml(DocumentXml);
  finally
    Rels.Free;
  end;
end;

procedure TWordDocumentReader.ReadMetadata;
begin
  FContent.Metadata := TMetadataParser.ParsePackage(FPackage);
end;

procedure TWordDocumentReader.ParseDocumentXml(const XmlContent: string);
begin
  FContent.Paragraphs.Clear;
  FContent.Tables.Clear;
  FContent.Body.Clear;

  const Xml = TXml.ReduceAlternateContent(XmlContent);
  for var Element in BodyElements(Xml) do
  begin
    const IsTable = Element.OpenTag.StartsWith('<' + ElementTable);
    if IsTable then
    begin
      ParseTable(Element.Inner);
    end
    else
    begin
      const ParagraphXml = Xml.Substring(Element.StartPos - 1, Element.EndPos - Element.StartPos);
      ParseParagraphs(ParagraphXml);
    end;
  end;
end;

// The top-level paragraphs and tables in document order. A paragraph inside
// a table cell belongs to its table. A table inside a paragraph, in a text
// box, is left to that paragraph, which reads it as nested paragraphs.
function TWordDocumentReader.BodyElements(const Xml: string): TArray<TXmlElement>;
begin
  const Paragraphs = TXml.FindElements(Xml, ElementParagraph);

  var Elements := TList<TXmlElement>.Create;
  try
    for var Table in TXml.FindElements(Xml, ElementTable) do
    begin
      if not IsWithin(Table, Paragraphs) then
        Elements.Add(Table);
    end;

    const Tables = Elements.ToArray;
    for var Paragraph in Paragraphs do
    begin
      if not IsWithin(Paragraph, Tables) then
        Elements.Add(Paragraph);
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

function TWordDocumentReader.IsWithin(const Element: TXmlElement; const Containers: TArray<TXmlElement>): Boolean;
begin
  for var Container in Containers do
  begin
    const Contains = ((Element.StartPos > Container.StartPos) and (Element.EndPos <= Container.EndPos));
    if Contains then
      Exit(True);
  end;

  Result := False;
end;

procedure TWordDocumentReader.ParseParagraphs(const Xml: string);
begin
  for var Element in TXml.FindElements(Xml, ElementParagraph) do
  begin
    var ParagraphXml := Element.Inner;
    var NestedParagraphs := TXml.FindElements(ParagraphXml, ElementParagraph);

    if Length(NestedParagraphs) > 0 then
    begin
      // A paragraph nested in a shape's text box is a paragraph in its own
      // right. It is read first, and removing it here keeps the runs that
      // follow the shape inside the hosting paragraph.
      ParseParagraphs(ParagraphXml);
      ParagraphXml := TXml.RemoveElements(ParagraphXml, NestedParagraphs);
    end;

    ParseParagraph(ParagraphXml);
  end;
end;

procedure TWordDocumentReader.ParseParagraph(const ParagraphXml: string);
begin
  const Para = BuildParagraph(ParagraphXml);

  if Para.GetRunCount > 0 then
    FContent.AddParagraph(Para)
  else
    Para.Free;
end;

function TWordDocumentReader.BuildParagraph(const ParagraphXml: string): TWordParagraph;
begin
  Result := TWordParagraph.Create;
  try
    ApplyParagraphProperties(Result, ParagraphXml);
    ParseParagraphContent(Result, ParagraphXml);
  except
    Result.Free;
    raise;
  end;
end;

// The paragraph's own w:pPr wins over its style: a direct w:outlineLvl over
// the style's level, a direct w:numPr over the numbering the style brings.
procedure TWordDocumentReader.ApplyParagraphProperties(const Para: TWordParagraph; const ParagraphXml: string);
begin
  const Properties = CurrentParagraphProperties(ParagraphXml);

  var Element: TXmlElement;
  if TXml.TryFindElement(Properties, ElementParagraphStyle, Element) then
    Para.SetStyleId(Element.Attribute(AttributeVal));

  const StyleId = FStyles.EffectiveStyleId(Para.GetStyleId);
  if TXml.TryFindElement(Properties, ElementOutlineLevel, Element) then
    Para.SetOutlineLevel(TWordStyleSheet.OutlineLevelFromValue(Element.Attribute(AttributeVal)))
  else
    Para.SetOutlineLevel(FStyles.OutlineLevelOf(StyleId));

  var NumId := NoNumId;
  var ListLevel := 0;
  FStyles.TryGetNumbering(StyleId, NumId, ListLevel);

  var Numbering: TXmlElement;
  if TXml.TryFindElement(Properties, ElementNumberingProperties, Numbering) then
  begin
    if TXml.TryFindElement(Numbering.Inner, ElementNumId, Element) then
      NumId := StrToIntDef(Element.Attribute(AttributeVal), NoNumId);
    if TXml.TryFindElement(Numbering.Inner, ElementListLevel, Element) then
      ListLevel := StrToIntDef(Element.Attribute(AttributeVal), 0);
  end;

  ApplyListStyle(Para, NumId, ListLevel);
end;

// A tracked formatting change (w:pPrChange) keeps the properties the paragraph
// had before the change; those are history, not what Word shows.
class function TWordDocumentReader.CurrentParagraphProperties(const ParagraphXml: string): string;
begin
  var Properties: TXmlElement;
  if not TXml.TryFindElement(ParagraphXml, ElementParagraphProperties, Properties) then
    Exit('');

  const TrackedChanges = TXml.FindElements(Properties.Inner, ElementParagraphPropertiesChange);
  Result := TXml.RemoveElements(Properties.Inner, TrackedChanges);
end;

procedure TWordDocumentReader.ApplyListStyle(const Para: TWordParagraph; const NumId, ListLevel: Integer);
begin
  const IsList = ((NumId <> NoNumId) and (NumId <> NumIdNoList));
  if not IsList then
    Exit;

  Para.SetListLevel(ListLevel);

  if FHasNumbering then
    Para.SetListStyle(FNumbering.ListStyleOf(NumId, ListLevel))
  else if NumId = LegacyBulletNumId then
    Para.SetListStyle(TListStyle.Bullet)
  else if NumId = LegacyNumberedNumId then
    Para.SetListStyle(TListStyle.Numbered);
end;

procedure TWordDocumentReader.ParseTable(const TableXml: string);
begin
  const Rows = TXml.FindElements(TableXml, ElementTableRow);

  var ColumnCount := 0;
  for var Row in Rows do
  begin
    const CellCount = Length(TXml.FindElements(Row.Inner, ElementTableCell));
    if CellCount > ColumnCount then
      ColumnCount := CellCount;
  end;

  const Table = TWordTable.Create(Length(Rows), ColumnCount);
  FContent.AddTable(Table);

  for var RowIndex := 0 to High(Rows) do
  begin
    const Cells = TXml.FindElements(Rows[RowIndex].Inner, ElementTableCell);
    for var ColumnIndex := 0 to High(Cells) do
      Table.GetCell(RowIndex, ColumnIndex).Text := CellText(Cells[ColumnIndex].Inner);
  end;
end;

function TWordDocumentReader.CellText(const CellXml: string): string;
begin
  var Lines := TList<string>.Create;
  try
    for var Element in TXml.FindElements(CellXml, ElementParagraph) do
    begin
      const Para: IWordParagraph = BuildParagraph(Element.Inner);
      if Para.RunCount > 0 then
        Lines.Add(Para.Text);
    end;

    Result := string.Join(sLineBreak, Lines.ToArray);
  finally
    Lines.Free;
  end;
end;

procedure TWordDocumentReader.ParseParagraphContent(const Para: TWordParagraph; const ParagraphXml: string);
begin
  var Hyperlinks := TXml.FindElements(ParagraphXml, ElementHyperlink);
  var Runs := TXml.FindElements(ParagraphXml, ElementRun);
  var NextHyperlink := 0;

  for var Run in Runs do
  begin
    while (NextHyperlink < Length(Hyperlinks)) and (Hyperlinks[NextHyperlink].StartPos < Run.StartPos) do
    begin
      ParseHyperlink(Para, Hyperlinks[NextHyperlink]);
      Inc(NextHyperlink);
    end;

    var IsHyperlinkRun := (NextHyperlink > 0) and (Run.EndPos <= Hyperlinks[NextHyperlink - 1].EndPos);
    if not IsHyperlinkRun then
      ParseRun(Para, Run.Inner, '');
  end;

  while NextHyperlink < Length(Hyperlinks) do
  begin
    ParseHyperlink(Para, Hyperlinks[NextHyperlink]);
    Inc(NextHyperlink);
  end;
end;

procedure TWordDocumentReader.ParseHyperlink(const Para: TWordParagraph; const Hyperlink: TXmlElement);
begin
  var Url := '';

  const RelationshipId = Hyperlink.Attribute(AttributeRelationshipId);
  if not RelationshipId.IsEmpty then
    FHyperlinks.TryGetValue(RelationshipId, Url);

  for var Run in TXml.FindElements(Hyperlink.Inner, ElementRun) do
    ParseRun(Para, Run.Inner, Url);
end;

procedure TWordDocumentReader.ParseRun(const Para: TWordParagraph; const RunXml, Hyperlink: string);
begin
  ParseRunImages(Para, RunXml);

  for var Match in TRegEx.Matches(RunXml, RunContentPattern, [roIgnoreCase]) do
  begin
    if Match.Value.StartsWith('<w:br') then
      Para.AddLineBreak
    else if Match.Value.StartsWith('<w:tab') then
      Para.AddTab
    else if Match.Groups.Count > 1 then
    begin
      var TextValue := TXml.Unescape(Match.Groups[1].Value);
      if TextValue <> '' then
        Para.AddRun(TextValue).Hyperlink := Hyperlink;
    end;
  end;
end;

// A picture in a run is a DrawingML a:blip (r:embed) or, in documents from
// older Word versions, a VML v:imagedata (r:id). Either names an image part
// through the document relationships.
procedure TWordDocumentReader.ParseRunImages(const Para: TWordParagraph; const RunXml: string);
begin
  for var Blip in TXml.FindElements(RunXml, ElementBlip) do
  begin
    var Image: TWordImage;
    if TryReadImage(Blip.Attribute(AttributeEmbed), RunXml, Image) then
      Para.AddImageRun(Image);
  end;

  for var ImageData in TXml.FindElements(RunXml, ElementVmlImageData) do
  begin
    var Image: TWordImage;
    if TryReadImage(ImageData.Attribute(AttributeRelationshipId), RunXml, Image) then
      Para.AddImageRun(Image);
  end;
end;

function TWordDocumentReader.TryReadImage(const RelationshipId, RunXml: string; out Image: TWordImage): Boolean;
begin
  var ImagePath: string;
  const IsKnownImage = ((not RelationshipId.IsEmpty) and
                        FImageParts.TryGetValue(RelationshipId, ImagePath) and
                        FPackage.PartExists(ImagePath));
  if not IsKnownImage then
    Exit(False);

  var Width := 0;
  var Height := 0;
  var Extent: TXmlElement;
  if TXml.TryFindElement(RunXml, ElementExtent, Extent) then
  begin
    Width := StrToIntDef(Extent.Attribute(AttributeExtentWidth), 0);
    Height := StrToIntDef(Extent.Attribute(AttributeExtentHeight), 0);
  end;

  const FileExtension = TPath.GetExtension(ImagePath);
  const Extension = FileExtension.TrimLeft(['.']).ToLower;
  Image := TWordImage.Create(FPackage.GetPartBytes(ImagePath), Extension, Width, Height);
  Result := True;
end;

procedure TWordDocumentReader.ParseDocumentRels(const XmlContent: string);
begin
  var Rels := TRelationships.Create;
  try
    Rels.LoadFromXml(XmlContent);

    for var Relationship in Rels.Relationships do
    begin
      if Relationship.RelType.EndsWith(RelTypeSuffixHyperlink) then
        FHyperlinks.AddOrSetValue(Relationship.Id, Relationship.Target)
      else if Relationship.RelType.EndsWith(RelTypeSuffixHeader) then
        AddFirstPartPath(KeyHeader, Relationship.Target)
      else if Relationship.RelType.EndsWith(RelTypeSuffixFooter) then
        AddFirstPartPath(KeyFooter, Relationship.Target)
      else if Relationship.RelType.EndsWith(RelTypeSuffixStyles) then
        AddFirstPartPath(KeyStyles, Relationship.Target)
      else if Relationship.RelType.EndsWith(RelTypeSuffixNumbering) then
        AddFirstPartPath(KeyNumbering, Relationship.Target)
      else if Relationship.RelType.EndsWith(RelTypeSuffixImage) then
        FImageParts.AddOrSetValue(Relationship.Id, TRelationships.ResolveTarget(PartDocument, Relationship.Target));
    end;
  finally
    Rels.Free;
  end;
end;

// Only the first part of a kind is read. Targets are relative to the
// document part or absolute from the package root, depending on the writer.
procedure TWordDocumentReader.AddFirstPartPath(const Key, Target: string);
begin
  if not FPartPaths.ContainsKey(Key) then
    FPartPaths.Add(Key, TRelationships.ResolveTarget(PartDocument, Target));
end;

procedure TWordDocumentReader.ParseHeaderFooterXml(const XmlContent: string; const Target: IWordHeaderFooter);
begin
  var Builder := TStringBuilder.Create;
  try
    for var Match in TRegEx.Matches(XmlContent, TextElementPattern, [roIgnoreCase]) do
      Builder.Append(TXml.Unescape(Match.Groups[1].Value));

    Target.Text := Builder.ToString;
  finally
    Builder.Free;
  end;
end;

end.
