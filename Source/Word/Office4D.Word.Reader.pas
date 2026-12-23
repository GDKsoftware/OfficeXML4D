unit Office4D.Word.Reader;

interface

uses
  System.Generics.Collections,
  System.RegularExpressions,
  Office4D.Word,
  Office4D.Package,
  Office4D.Word.Model,
  Office4D.Relationships,
  Office4D.Word.RunTokens,
  Office4D.Xml;

type
  /// <summary>
  /// Fills a TWordDocumentContent from an opened .docx package. Reading is
  /// structural: elements are located with TXml.FindElements, which knows about
  /// nesting, so a w:p inside a shape's text box is a paragraph of its own and
  /// not the end of the paragraph hosting the shape.
  /// </summary>
  TWordDocumentReader = class
  private
    FPackage: TOXMLPackage;
    FContent: TWordDocumentContent;
    FDocumentRels: TRelationships;

    procedure ReadHeaderFooter(const HyperlinkMap: TDictionary<string, string>);
    procedure ReadDocument(const HyperlinkMap: TDictionary<string, string>);
    procedure ReadMetadata;

    procedure ParseDocumentXml(const XmlContent: string; const HyperlinkMap: TDictionary<string, string>);
    procedure ParseParagraphs(const Xml: string; const HyperlinkMap: TDictionary<string, string>; const Depth: Integer);
    procedure ParseParagraph(const ParagraphXml: string; const HyperlinkMap: TDictionary<string, string>);
    procedure ParseParagraphContent(const Para: TWordParagraph; const ParagraphXml: string;
      const HyperlinkMap: TDictionary<string, string>);
    procedure ParseHyperlink(const Para: TWordParagraph; const Hyperlink: TXmlElement;
      const HyperlinkMap: TDictionary<string, string>);
    procedure ParseRun(const Para: TWordParagraph; const RunXml, Hyperlink: string);
    function FindPictures(const RunXml: string): TDictionary<Integer, TXmlElement>;
    procedure ParseRunToken(const Para: TWordParagraph; const Token: TWordRunToken; const PicturesByStart: TDictionary<Integer, TXmlElement>;
                            const Hyperlink: string);
    procedure AddTextRun(const Para: TWordParagraph; const EscapedText, Hyperlink: string);
    procedure ParsePicture(const Para: TWordParagraph; const Picture: TXmlElement);
    procedure ParseDrawing(const Para: TWordParagraph; const DrawingXml: string);
    function TryGetDrawingExtent(const DrawingXml: string; out Width, Height: Integer): Boolean;
    procedure ParseVmlPicture(const Para: TWordParagraph; const PictureXml: string);
    function VmlLengthOf(const Style, PropertyName: string): Integer;
    function EmuPerVmlUnit(const LengthUnit: string): Integer;
    procedure AddImageRun(const Para: TWordParagraph; const RelationshipId: string; const Width, Height: Integer);
    function TryResolveImagePart(const RelationshipId: string; out PartName: string): Boolean;
    function ExtensionOfPart(const PartName: string): string;
    procedure ApplyListStyle(const Para: TWordParagraph; const ParagraphXml: string);
    procedure ParseDocumentRels(const Hyperlinks: TDictionary<string, string>);
    procedure AddFirstPartPath(const Hyperlinks: TDictionary<string, string>; const Key, Target: string);
    procedure ParseHeaderFooterXml(const XmlContent: string; const Target: IWordHeaderFooter);
  public
    constructor Create(const Package: TOXMLPackage; const Content: TWordDocumentContent);
    destructor Destroy; override;

    procedure Read;
  end;

implementation

uses
  System.SysUtils,
  Office4D.Errors,
  Office4D.Metadata,
  Office4D.Types,
  Office4D.Word.PageNumber;

const
  PartDocument = 'word/document.xml';
  PartDocumentRels = 'word/_rels/document.xml.rels';
  KeyHeader = '__header__';
  KeyFooter = '__footer__';

  ElementParagraph = 'w:p';
  ElementRun = 'w:r';
  ElementHyperlink = 'w:hyperlink';
  ElementNumId = 'w:numId';
  AttributeVal = 'w:val';
  AttributeRelationshipId = 'r:id';

  AttributeEmbed        = 'r:embed';
  AttributeStyle        = 'style';
  AttributeExtentWidth  = 'cx';
  AttributeExtentHeight = 'cy';

  ElementDrawing      = 'w:drawing';
  ElementPicture      = 'w:pict';
  ElementExtent       = 'wp:extent';
  ElementBlip         = 'a:blip';
  ElementVmlShape     = 'v:shape';
  ElementVmlImageData = 'v:imagedata';
  DrawingOpenTag      = '<' + ElementDrawing;

  RelTypeSuffixHyperlink = '/hyperlink';
  RelTypeSuffixHeader    = '/header';
  RelTypeSuffixFooter    = '/footer';
  RelTypeSuffixImage     = '/image';

  PartSeparator      = '/';
  ExtensionSeparator = '.';
  UnknownSize        = 0;

  VmlWidthProperty       = 'width';
  VmlHeightProperty      = 'height';
  VmlLengthPatternFormat = '(?:^|;)\s*%s\s*:\s*([0-9]*\.?[0-9]+)\s*(pt|in|cm|mm|px)?\s*(?:;|$)';
  VmlUnitPoint           = 'pt';
  VmlUnitInch            = 'in';
  VmlUnitCentimeter      = 'cm';
  VmlUnitMillimeter      = 'mm';
  EmuPerPoint            = 12700;
  EmuPerInch             = 914400;
  EmuPerCentimeter       = 360000;
  EmuPerMillimeter       = 36000;
  EmuPerPixel            = 9525;

  OutermostDepth = 1;

  ParagraphsTooDeepMessage = 'Paragraphs are nested more than %d levels deep';

  UnknownRunTokenMessage = 'Unsupported run token: %d';

{ TWordDocumentReader }

constructor TWordDocumentReader.Create(const Package: TOXMLPackage; const Content: TWordDocumentContent);
begin
  inherited Create;
  FPackage := Package;
  FContent := Content;
  FDocumentRels := TRelationships.Create;
end;

destructor TWordDocumentReader.Destroy;
begin
  FDocumentRels.Free;
  inherited;
end;

procedure TWordDocumentReader.Read;
begin
  var HyperlinkMap := TDictionary<string, string>.Create;
  try
    if FPackage.PartExists(PartDocumentRels) then
    begin
      const DocumentRelsXml = FPackage.GetPartContent(PartDocumentRels);
      FDocumentRels.LoadFromXml(DocumentRelsXml);
      ParseDocumentRels(HyperlinkMap);
      ReadHeaderFooter(HyperlinkMap);
    end;

    ReadDocument(HyperlinkMap);
  finally
    HyperlinkMap.Free;
  end;

  ReadMetadata;
end;

procedure TWordDocumentReader.ReadHeaderFooter(const HyperlinkMap: TDictionary<string, string>);
begin
  if HyperlinkMap.ContainsKey(KeyHeader) then
  begin
    const HeaderPath = HyperlinkMap[KeyHeader];
    if FPackage.PartExists(HeaderPath) then
      ParseHeaderFooterXml(FPackage.GetPartContent(HeaderPath), FContent.Header);
  end;

  if HyperlinkMap.ContainsKey(KeyFooter) then
  begin
    const FooterPath = HyperlinkMap[KeyFooter];
    if FPackage.PartExists(FooterPath) then
      ParseHeaderFooterXml(FPackage.GetPartContent(FooterPath), FContent.Footer);
  end;
end;

procedure TWordDocumentReader.ReadDocument(const HyperlinkMap: TDictionary<string, string>);
begin
  var Rels := TRelationships.Create;
  try
    Rels.LoadFromXml(FPackage.GetPartContent(PartRootRels));
    const DocumentTarget = Rels.GetTargetByType(RelTypeOfficeDocument);
    if DocumentTarget.IsEmpty then
      Exit;

    const DocumentPath = TRelationships.ResolveTarget('', DocumentTarget);
    const DocumentXml = FPackage.GetPartContent(DocumentPath);
    ParseDocumentXml(DocumentXml, HyperlinkMap);
  finally
    Rels.Free;
  end;
end;

procedure TWordDocumentReader.ReadMetadata;
begin
  FContent.Metadata := TMetadataParser.ParsePackage(FPackage);
end;

procedure TWordDocumentReader.ParseDocumentXml(const XmlContent: string;
  const HyperlinkMap: TDictionary<string, string>);
begin
  FContent.Paragraphs.Clear;

  const MaxNestingDepth = FPackage.ReadLimits.GetNestingDepthLimit;
  const DocumentXml     = TXml.ReduceAlternateContent(XmlContent, MaxNestingDepth);
  ParseParagraphs(DocumentXml, HyperlinkMap, OutermostDepth);
end;

procedure TWordDocumentReader.ParseParagraphs(const Xml: string; const HyperlinkMap: TDictionary<string, string>;
                                              const Depth: Integer);
begin
  const Paragraphs = TXml.FindElements(Xml, ElementParagraph);
  const HasParagraphs = (Length(Paragraphs) > 0);
  if not HasParagraphs then
    Exit;

  const MaxNestingDepth = FPackage.ReadLimits.GetNestingDepthLimit;
  const IsTooDeep = (Depth > MaxNestingDepth);
  if IsTooDeep then
    raise ENestingTooDeep.CreateFmt(ParagraphsTooDeepMessage, [MaxNestingDepth]);

  for var Element in Paragraphs do
  begin
    var ParagraphXml := Element.Inner;
    var NestedParagraphs := TXml.FindElements(ParagraphXml, ElementParagraph);

    if Length(NestedParagraphs) > 0 then
    begin
      // A paragraph nested in a shape's text box is a paragraph in its own
      // right. It is read first, and removing it here keeps the runs that
      // follow the shape inside the hosting paragraph.
      ParseParagraphs(ParagraphXml, HyperlinkMap, Depth + 1);
      ParagraphXml := TXml.RemoveElements(ParagraphXml, NestedParagraphs);
    end;

    ParseParagraph(ParagraphXml, HyperlinkMap);
  end;
end;

procedure TWordDocumentReader.ParseParagraph(const ParagraphXml: string;
  const HyperlinkMap: TDictionary<string, string>);
begin
  const Paragraph = TWordParagraph.Create;
  const OwnedParagraph: IWordParagraph = Paragraph;

  ApplyListStyle(Paragraph, ParagraphXml);
  ParseParagraphContent(Paragraph, ParagraphXml, HyperlinkMap);

  const HasRuns = (Paragraph.GetRunCount > 0);
  if HasRuns then
    FContent.Paragraphs.Add(OwnedParagraph);
end;

procedure TWordDocumentReader.ApplyListStyle(const Para: TWordParagraph; const ParagraphXml: string);
begin
  var NumIdElement: TXmlElement;
  if not TXml.TryFindElement(ParagraphXml, ElementNumId, NumIdElement) then
    Exit;

  var NumId := StrToIntDef(NumIdElement.Attribute(AttributeVal), 0);
  if NumId = 1 then
    Para.SetListStyle(TListStyle.Bullet)
  else if NumId = 2 then
    Para.SetListStyle(TListStyle.Numbered);
end;

procedure TWordDocumentReader.ParseParagraphContent(const Para: TWordParagraph; const ParagraphXml: string;
  const HyperlinkMap: TDictionary<string, string>);
begin
  var Hyperlinks := TXml.FindElements(ParagraphXml, ElementHyperlink);
  var Runs := TXml.FindElements(ParagraphXml, ElementRun);
  var NextHyperlink := 0;

  for var Run in Runs do
  begin
    while (NextHyperlink < Length(Hyperlinks)) and (Hyperlinks[NextHyperlink].StartPos < Run.StartPos) do
    begin
      ParseHyperlink(Para, Hyperlinks[NextHyperlink], HyperlinkMap);
      Inc(NextHyperlink);
    end;

    var IsHyperlinkRun := (NextHyperlink > 0) and (Run.EndPos <= Hyperlinks[NextHyperlink - 1].EndPos);
    if not IsHyperlinkRun then
      ParseRun(Para, Run.Inner, '');
  end;

  while NextHyperlink < Length(Hyperlinks) do
  begin
    ParseHyperlink(Para, Hyperlinks[NextHyperlink], HyperlinkMap);
    Inc(NextHyperlink);
  end;
end;

procedure TWordDocumentReader.ParseHyperlink(const Para: TWordParagraph; const Hyperlink: TXmlElement;
  const HyperlinkMap: TDictionary<string, string>);
begin
  var Url := '';

  const RelationshipId = Hyperlink.Attribute(AttributeRelationshipId);
  if not RelationshipId.IsEmpty then
    HyperlinkMap.TryGetValue(RelationshipId, Url);

  for var Run in TXml.FindElements(Hyperlink.Inner, ElementRun) do
    ParseRun(Para, Run.Inner, Url);
end;

procedure TWordDocumentReader.ParseRun(const Para: TWordParagraph; const RunXml, Hyperlink: string);
begin
  const PicturesByStart = FindPictures(RunXml);
  try
    const Tokenizer = TWordRunTokenizer.Create(RunXml);
    try
      var Token: TWordRunToken;
      while Tokenizer.TryReadNext(Token) do
      begin
        ParseRunToken(Para, Token, PicturesByStart, Hyperlink);
      end;
    finally
      Tokenizer.Free;
    end;
  finally
    PicturesByStart.Free;
  end;
end;

// The pictures of a run by the position their element starts at. The caller
// frees the result.
function TWordDocumentReader.FindPictures(const RunXml: string): TDictionary<Integer, TXmlElement>;
begin
  const Drawings    = TXml.FindElements(RunXml, ElementDrawing);
  const VmlPictures = TXml.FindElements(RunXml, ElementPicture);

  Result := TDictionary<Integer, TXmlElement>.Create;
  for var Picture in Drawings + VmlPictures do
  begin
    Result.AddOrSetValue(Picture.StartPos, Picture);
  end;
end;

procedure TWordDocumentReader.ParseRunToken(const Para: TWordParagraph; const Token: TWordRunToken;
                                            const PicturesByStart: TDictionary<Integer, TXmlElement>; const Hyperlink: string);
begin
  case Token.Kind of
    TWordRunTokenKind.Text      : AddTextRun(Para, Token.EscapedText, Hyperlink);
    TWordRunTokenKind.LineBreak : Para.AddLineBreak;
    TWordRunTokenKind.Tab       : Para.AddTab;
    TWordRunTokenKind.Picture   :
      begin
        // A picture element that is never closed is not in PicturesByStart.
        var Picture: TXmlElement;
        if PicturesByStart.TryGetValue(Token.Position, Picture) then
          ParsePicture(Para, Picture);
      end;
  else
    raise ENotSupportedException.CreateFmt(UnknownRunTokenMessage, [Ord(Token.Kind)]);
  end;
end;

procedure TWordDocumentReader.AddTextRun(const Para: TWordParagraph; const EscapedText, Hyperlink: string);
begin
  const TextValue = TXml.Unescape(EscapedText);
  const HasText   = (TextValue <> '');
  if not HasText then
    Exit;

  const Run = Para.AddRun(TextValue);
  Run.Hyperlink := Hyperlink;
end;

procedure TWordDocumentReader.ParsePicture(const Para: TWordParagraph; const Picture: TXmlElement);
begin
  const OpenTag   = Picture.OpenTag;
  const IsDrawing = OpenTag.StartsWith(DrawingOpenTag);
  if IsDrawing then
    ParseDrawing(Para, Picture.Inner)
  else
    ParseVmlPicture(Para, Picture.Inner);
end;

procedure TWordDocumentReader.ParseDrawing(const Para: TWordParagraph; const DrawingXml: string);
begin
  var Width: Integer;
  var Height: Integer;
  if not TryGetDrawingExtent(DrawingXml, Width, Height) then
  begin
    Width  := UnknownSize;
    Height := UnknownSize;
  end;

  for var Blip in TXml.FindElements(DrawingXml, ElementBlip) do
  begin
    const RelationshipId = Blip.Attribute(AttributeEmbed);
    AddImageRun(Para, RelationshipId, Width, Height);
  end;
end;

function TWordDocumentReader.TryGetDrawingExtent(const DrawingXml: string; out Width, Height: Integer): Boolean;
begin
  var Extent: TXmlElement;
  Result := TXml.TryFindElement(DrawingXml, ElementExtent, Extent);
  if not Result then
    Exit;

  const WidthText  = Extent.Attribute(AttributeExtentWidth);
  const HeightText = Extent.Attribute(AttributeExtentHeight);
  Width  := StrToIntDef(WidthText, UnknownSize);
  Height := StrToIntDef(HeightText, UnknownSize);
end;

procedure TWordDocumentReader.ParseVmlPicture(const Para: TWordParagraph; const PictureXml: string);
begin
  for var Shape in TXml.FindElements(PictureXml, ElementVmlShape) do
  begin
    const Style  = Shape.Attribute(AttributeStyle);
    const Width  = VmlLengthOf(Style, VmlWidthProperty);
    const Height = VmlLengthOf(Style, VmlHeightProperty);

    for var ImageData in TXml.FindElements(Shape.Inner, ElementVmlImageData) do
    begin
      const RelationshipId = ImageData.Attribute(AttributeRelationshipId);
      AddImageRun(Para, RelationshipId, Width, Height);
    end;
  end;
end;

function TWordDocumentReader.VmlLengthOf(const Style, PropertyName: string): Integer;
begin
  const Pattern = Format(VmlLengthPatternFormat, [PropertyName]);
  const Match   = TRegEx.Match(Style, Pattern, [roIgnoreCase]);
  if not Match.Success then
    Exit(UnknownSize);

  const AmountText  = Match.Groups[1].Value;
  const LengthUnit  = Match.Groups[2].Value;
  const Amount      = StrToFloatDef(AmountText, UnknownSize, TFormatSettings.Invariant);
  const EmuPerUnit  = EmuPerVmlUnit(LengthUnit);
  const Emu: Double = Amount * EmuPerUnit;
  const IsInRange   = ((Emu >= 0) and (Emu <= MaxInt));
  if not IsInRange then
    Exit(UnknownSize);

  Result := Round(Emu);
end;

function TWordDocumentReader.EmuPerVmlUnit(const LengthUnit: string): Integer;
begin
  if SameText(LengthUnit, VmlUnitPoint) then
    Result := EmuPerPoint
  else if SameText(LengthUnit, VmlUnitInch) then
    Result := EmuPerInch
  else if SameText(LengthUnit, VmlUnitCentimeter) then
    Result := EmuPerCentimeter
  else if SameText(LengthUnit, VmlUnitMillimeter) then
    Result := EmuPerMillimeter
  else
    Result := EmuPerPixel;
end;

procedure TWordDocumentReader.AddImageRun(const Para: TWordParagraph; const RelationshipId: string;
                                          const Width, Height: Integer);
begin
  var PartName: string;
  if not TryResolveImagePart(RelationshipId, PartName) then
    Exit;

  const ImageBytes = FPackage.GetPartBytes(PartName);
  const Extension  = ExtensionOfPart(PartName);
  var Image := TWordImage.Create(ImageBytes, Extension, Width, Height);
  Image.PartName := PartName;
  Para.AddImageRun(Image);
end;

function TWordDocumentReader.TryResolveImagePart(const RelationshipId: string; out PartName: string): Boolean;
begin
  var Relationship: TRelationship;
  const IsKnown = FDocumentRels.TryGetById(RelationshipId, Relationship);
  if not IsKnown then
    Exit(False);

  const RelType    = Relationship.RelType;
  const IsImage    = RelType.EndsWith(RelTypeSuffixImage);
  const IsEmbedded = (IsImage and not Relationship.IsExternal);
  if not IsEmbedded then
    Exit(False);

  PartName := TRelationships.ResolveTarget(PartDocument, Relationship.Target);
  Result   := FPackage.PartExists(PartName);
end;

function TWordDocumentReader.ExtensionOfPart(const PartName: string): string;
begin
  const FileNameStart  = PartName.LastIndexOf(PartSeparator) + 1;
  const FileName       = PartName.Substring(FileNameStart);
  const SeparatorIndex = FileName.LastIndexOf(ExtensionSeparator);
  const HasExtension   = (SeparatorIndex >= 0);
  if not HasExtension then
    Exit('');

  const Extension = FileName.Substring(SeparatorIndex + 1);
  Result := Extension.ToLower;
end;

procedure TWordDocumentReader.ParseDocumentRels(const Hyperlinks: TDictionary<string, string>);
begin
  for var Relationship in FDocumentRels.Relationships do
  begin
    const RelType     = Relationship.RelType;
    const IsHyperlink = RelType.EndsWith(RelTypeSuffixHyperlink);
    const IsHeader    = RelType.EndsWith(RelTypeSuffixHeader);
    const IsFooter    = RelType.EndsWith(RelTypeSuffixFooter);

    if IsHyperlink then
      Hyperlinks.AddOrSetValue(Relationship.Id, Relationship.Target)
    else if IsHeader then
      AddFirstPartPath(Hyperlinks, KeyHeader, Relationship.Target)
    else if IsFooter then
      AddFirstPartPath(Hyperlinks, KeyFooter, Relationship.Target);
  end;
end;

// Only the first header and footer are read. Their targets are relative to the
// document part or absolute from the package root, depending on the writer.
procedure TWordDocumentReader.AddFirstPartPath(const Hyperlinks: TDictionary<string, string>;
                                               const Key, Target: string);
begin
  if not Hyperlinks.ContainsKey(Key) then
    Hyperlinks.Add(Key, TRelationships.ResolveTarget(PartDocument, Target));
end;

procedure TWordDocumentReader.ParseHeaderFooterXml(const XmlContent: string; const Target: IWordHeaderFooter);
begin
  var PageNumberFormat: string;
  var Content: string;
  const HasPageNumber = TWordPageNumberParagraph.TryExtract(XmlContent, PageNumberFormat, Content);

  var Builder := TStringBuilder.Create;
  try
    const Tokenizer = TWordRunTokenizer.Create(Content);
    try
      var Token: TWordRunToken;
      while Tokenizer.TryReadNext(Token) do
      begin
        const IsText = (Token.Kind = TWordRunTokenKind.Text);
        if IsText then
          Builder.Append(TXml.Unescape(Token.EscapedText));
      end;
    finally
      Tokenizer.Free;
    end;

    Target.Text := Builder.ToString;
    Target.ShowPageNumber := HasPageNumber;
    if HasPageNumber then
      Target.PageNumberFormat := PageNumberFormat;
  finally
    Builder.Free;
  end;
end;

end.
