unit Office4D.Word.Writer;

interface

uses
  System.Generics.Collections,
  System.Zip,
  Office4D.Word,
  Office4D.Word.Model;

type
  /// <summary>
  /// Turns a TWordDocumentContent into the parts of a .docx and adds them to a
  /// zip. Generating the XML and deciding which parts exist belong together:
  /// the relationship ids in document.xml and document.xml.rels are counted out
  /// on both sides and have to agree.
  /// </summary>
  TWordDocumentWriter = class
  private
    FContent: TWordDocumentContent;

    function GenerateContentTypesXml: string;
    function GenerateRootRelsXml: string;
    function GenerateDocumentXml: string;
    function GenerateDocumentRelsXml: string;
    function GenerateHeaderXml: string;
    function GenerateFooterXml: string;
    function GenerateNumberingXml: string;
    function GenerateSettingsXml: string;
    function GenerateBorderXml(const ElementName: string; const Border: TTableBorder): string; overload;
    function GenerateBorderXml(const ElementName: string; const Border: TTableBorder; const Space: Integer): string; overload;
    function GenerateBorderAttributesXml(const Border: TTableBorder): string;
    function GenerateRunPropertiesXml(const FontName: string; const Bold, Italic, Underline: Boolean;
      const FontSize: Integer; const FontColor: string): string;
    function GenerateAlignmentXml(const Alignment: TParagraphAlignment): string;
    function GenerateParagraphBorderXml(const Border: TTableBorder; Space: Integer): string;
    function GenerateTableXml(const Table: IWordTable): string;
    function GenerateTableGridXml(const Table: TWordTable): string;
    function GenerateCellParagraphXml(const Cell: TWordTableCell): string;
    function GenerateTablesAt(const ParagraphIndex: Integer; const IsEndOfBody: Boolean): string;
    function GenerateHeaderFooterParagraphsXml(const Part: IWordHeaderFooter): string;
    function GenerateDrawingXml(const ImageRun: TWordRun; ImageIndex: Integer; RelIdOffset: Integer): string;
    function CollectHyperlinks: TList<string>;
    function IndexHyperlinks(const Hyperlinks: TList<string>): TDictionary<string, Integer>;
    function CollectImages: TList<TWordRun>;
    function GetImageExtension(const Image: TWordImage): string;
    function GetImageContentType(const Extension: string): string;
    function HasListParagraphs: Boolean;
    function HasHeader: Boolean;
    function HasFooter: Boolean;
  public
    constructor Create(const Content: TWordDocumentContent);

    procedure WriteParts(const Zip: TZipFile);
  end;

implementation

uses
  System.SysUtils,
  Office4D.Errors,
  Office4D.Types,
  Office4D.Word.PageNumber,
  Office4D.Xml;

const
  WordprocessingNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  DrawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  WpDrawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  PictureNs = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

  PartDocumentRels = 'word/_rels/document.xml.rels';
  PartSettings = 'word/settings.xml';

  WordCompatibilityUri = 'http://schemas.microsoft.com/office/word';
  CompatibilityModeWord2013AndLater = 15;

  BorderXmlFormat               = '<%s%s/>';
  SpacedBorderXmlFormat         = '<%s%s w:space="%d"/>';
  BorderStyleAttributeFormat    = ' w:val="%s"';
  BorderWidthAttributeFormat    = ' w:sz="%d"';
  BorderColorAttributeFormat    = ' w:color="%s"';
  UnsupportedBorderStyleMessage = 'Unsupported border style: %d';

  TableGridStartXml            = '<w:tblGrid>';
  TableGridEndXml              = '</w:tblGrid>';
  GridColumnXml                = '<w:gridCol/>';
  GridColumnWithWidthXmlFormat = '<w:gridCol w:w="%d"/>';

  ContentTypeJpeg = 'image/jpeg';
  ContentTypePng  = 'image/png';
  ContentTypeTiff = 'image/tiff';

  ImageExtensions: array[0..9] of string   = ('jpg', 'jpeg', 'png', 'gif', 'bmp', 'emf', 'wmf', 'tif', 'tiff', 'svg');
  ImageContentTypes: array[0..9] of string = (ContentTypeJpeg, ContentTypeJpeg, ContentTypePng, 'image/gif', 'image/bmp',
                                              'image/x-emf', 'image/x-wmf', ContentTypeTiff, ContentTypeTiff,
                                              'image/svg+xml');

  DefaultImageContentType = ContentTypePng;
  UnknownImageExtension   = 'bin';

{ TWordDocumentWriter }

constructor TWordDocumentWriter.Create(const Content: TWordDocumentContent);
begin
  inherited Create;
  FContent := Content;
end;

function TWordDocumentWriter.CollectHyperlinks: TList<string>;
begin
  Result := TList<string>.Create;

  const KnownHyperlinks = TDictionary<string, Boolean>.Create;
  try
    for var Para in FContent.Paragraphs do
    begin
      for var RunIndex := 0 to Para.RunCount - 1 do
      begin
        const Hyperlink = Para.Runs[RunIndex].Hyperlink;
        const IsNewHyperlink = ((Hyperlink <> '') and not KnownHyperlinks.ContainsKey(Hyperlink));
        if IsNewHyperlink then
        begin
          KnownHyperlinks.Add(Hyperlink, True);
          Result.Add(Hyperlink);
        end;
      end;
    end;
  finally
    KnownHyperlinks.Free;
  end;
end;

// The 1-based number of every hyperlink in Hyperlinks, which holds each one
// once. The caller frees the result.
function TWordDocumentWriter.IndexHyperlinks(const Hyperlinks: TList<string>): TDictionary<string, Integer>;
begin
  Result := TDictionary<string, Integer>.Create;
  for var Index := 0 to Hyperlinks.Count - 1 do
  begin
    Result.Add(Hyperlinks[Index], Index + 1);
  end;
end;

function TWordDocumentWriter.HasListParagraphs: Boolean;
begin
  for var Para in FContent.Paragraphs do
    if Para.ListStyle <> TListStyle.None then
      Exit(True);
  Result := False;
end;

function TWordDocumentWriter.GenerateNumberingXml: string;
begin
  Result :=
    XmlDeclaration + sLineBreak +
    '<w:numbering xmlns:w="' + WordprocessingNs + '">' +
    '<w:abstractNum w:abstractNumId="0">' +
    '<w:lvl w:ilvl="0">' +
    '<w:start w:val="1"/>' +
    '<w:numFmt w:val="bullet"/>' +
    '<w:lvlText w:val=""/>' +
    '<w:lvlJc w:val="left"/>' +
    '</w:lvl>' +
    '</w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="1">' +
    '<w:lvl w:ilvl="0">' +
    '<w:start w:val="1"/>' +
    '<w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/>' +
    '<w:lvlJc w:val="left"/>' +
    '</w:lvl>' +
    '</w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
    '</w:numbering>';
end;

function TWordDocumentWriter.GenerateSettingsXml: string;
begin
  const CompatibilityModeSetting = Format('<w:compatSetting w:name="compatibilityMode" w:uri="%s" w:val="%d"/>',
                                         [WordCompatibilityUri, CompatibilityModeWord2013AndLater]);

  Result :=
    XmlDeclaration + sLineBreak +
    '<w:settings xmlns:w="' + WordprocessingNs + '">' +
    '<w:compat>' +
    CompatibilityModeSetting +
    '</w:compat>' +
    '</w:settings>';
end;

function TWordDocumentWriter.GenerateContentTypesXml: string;
begin
  var NumberingOverride := '';
  if HasListParagraphs then
    NumberingOverride := '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>';

  var HeaderOverride := '';
  if HasHeader then
    HeaderOverride := '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>';

  var FooterOverride := '';
  if HasFooter then
    FooterOverride := '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>';

  var ImageDefaults := '';
  var Images := CollectImages;
  try
    var Extensions := TList<string>.Create;
    try
      for var ImgRun in Images do
      begin
        var Ext := GetImageExtension(ImgRun.GetImage);
        if not Extensions.Contains(Ext) then
        begin
          Extensions.Add(Ext);
          ImageDefaults := ImageDefaults + '<Default Extension="' + Ext + '" ContentType="' + GetImageContentType(Ext) + '"/>';
        end;
      end;
    finally
      Extensions.Free;
    end;
  finally
    Images.Free;
  end;

  Result :=
    XmlDeclaration + sLineBreak +
    '<Types xmlns="' + NsContentTypes + '">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    ImageDefaults +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/' + PartSettings + '" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    NumberingOverride +
    HeaderOverride +
    FooterOverride +
    '</Types>';
end;

function TWordDocumentWriter.GenerateRootRelsXml: string;
begin
  Result :=
    XmlDeclaration + sLineBreak +
    '<Relationships xmlns="' + NsPackageRelationships + '">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>';
end;

function TWordDocumentWriter.GenerateDocumentRelsXml: string;
begin
  var Hyperlinks := CollectHyperlinks;
  var Images := CollectImages;
  try
    var RelsContent := '';
    var NextId := 1;

    if HasListParagraphs then
    begin
      RelsContent := RelsContent +
        '<Relationship Id="rId' + IntToStr(NextId) + '" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" ' +
        'Target="numbering.xml"/>';
      Inc(NextId);
    end;

    if HasHeader then
    begin
      RelsContent := RelsContent +
        '<Relationship Id="rId' + IntToStr(NextId) + '" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" ' +
        'Target="header1.xml"/>';
      Inc(NextId);
    end;

    if HasFooter then
    begin
      RelsContent := RelsContent +
        '<Relationship Id="rId' + IntToStr(NextId) + '" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" ' +
        'Target="footer1.xml"/>';
      Inc(NextId);
    end;

    for var I := 0 to Hyperlinks.Count - 1 do
    begin
      RelsContent := RelsContent +
        '<Relationship Id="rId' + IntToStr(NextId + I) + '" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" ' +
        'Target="' + TXml.Escape(Hyperlinks[I]) + '" TargetMode="External"/>';
    end;
    NextId := NextId + Hyperlinks.Count;

    for var I := 0 to Images.Count - 1 do
    begin
      var ImgRun := Images[I];
      var Ext := GetImageExtension(ImgRun.GetImage);
      RelsContent := RelsContent +
        '<Relationship Id="rId' + IntToStr(NextId + I) + '" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
        'Target="media/image' + IntToStr(I + 1) + '.' + Ext + '"/>';
    end;
    NextId := NextId + Images.Count;

    RelsContent := RelsContent +
      Format('<Relationship Id="rId%d" Type="%s/settings" Target="settings.xml"/>',
             [NextId, NsOfficeDocumentRelationships]);

    Result :=
      XmlDeclaration + sLineBreak +
      '<Relationships xmlns="' + NsPackageRelationships + '">' +
      RelsContent +
      '</Relationships>';
  finally
    Hyperlinks.Free;
    Images.Free;
  end;
end;

function TWordDocumentWriter.GenerateDocumentXml: string;
begin
  var Hyperlinks := CollectHyperlinks;
  const HyperlinkIds = IndexHyperlinks(Hyperlinks);
  var Images := CollectImages;
  try
    var Body := '';
    var HyperlinkIdOffset := 0;
    if HasListParagraphs then
      Inc(HyperlinkIdOffset);
    if HasHeader then
      Inc(HyperlinkIdOffset);
    if HasFooter then
      Inc(HyperlinkIdOffset);

    var ImageIdOffset := HyperlinkIdOffset + Hyperlinks.Count;
    var ImageIndex := 0;

    for var I := 0 to FContent.Paragraphs.Count - 1 do
    begin
      Body := Body + GenerateTablesAt(I, False);

      var Para := FContent.Paragraphs[I];
      Body := Body + '<w:p>';

      const HasSpacing = (Para.LineSpacing.Line > 0) or (Para.LineSpacing.Before > 0) or (Para.LineSpacing.After > 0);
      const HasIndent = (Para.Indent.Left > 0) or (Para.Indent.Right > 0) or (Para.Indent.FirstLine <> 0);
      const NeedPPr = (Para.ListStyle <> TListStyle.None) or (Para.Alignment <> TParagraphAlignment.Left) or HasSpacing or HasIndent or Para.KeepWithNext or
                        (Para.Shading <> '') or (Para.Border.Style <> TBorderStyle.None);
      if NeedPPr then
      begin
        Body := Body + '<w:pPr>';
        if Para.KeepWithNext then
          Body := Body + '<w:keepNext/>';
        if Para.ListStyle <> TListStyle.None then
        begin
          var NumId := '1';
          if Para.ListStyle = TListStyle.Numbered then
            NumId := '2';
          Body := Body + '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="' + NumId + '"/></w:numPr>';
        end;
        if Para.Border.Style <> TBorderStyle.None then
          Body := Body + GenerateParagraphBorderXml(Para.Border, Para.BorderSpace);
        if Para.Shading <> '' then
          Body := Body + '<w:shd w:val="clear" w:color="auto" w:fill="' + TXml.Escape(Para.Shading) + '"/>';
        if HasSpacing then
        begin
          var SpacingAttrs := '';
          // Zero is written too: a viewer that adds its own space between
          // paragraphs would otherwise open gaps where none were asked for.
          SpacingAttrs := SpacingAttrs + ' w:before="' + IntToStr(Para.LineSpacing.Before) + '"';
          SpacingAttrs := SpacingAttrs + ' w:after="' + IntToStr(Para.LineSpacing.After) + '"';
          if Para.LineSpacing.Line > 0 then
          begin
            SpacingAttrs := SpacingAttrs + ' w:line="' + IntToStr(Para.LineSpacing.Line) + '"';
            var RuleValue := 'auto';
            case Para.LineSpacing.Rule of
              TLineSpacingRule.Exact: RuleValue := 'exact';
              TLineSpacingRule.AtLeast: RuleValue := 'atLeast';
            end;
            SpacingAttrs := SpacingAttrs + ' w:lineRule="' + RuleValue + '"';
          end;
          Body := Body + '<w:spacing' + SpacingAttrs + '/>';
        end;
        if HasIndent then
        begin
          var IndentAttrs := '';
          if Para.Indent.Left > 0 then
            IndentAttrs := IndentAttrs + ' w:left="' + IntToStr(Para.Indent.Left) + '"';
          if Para.Indent.Right > 0 then
            IndentAttrs := IndentAttrs + ' w:right="' + IntToStr(Para.Indent.Right) + '"';
          if Para.Indent.FirstLine > 0 then
            IndentAttrs := IndentAttrs + ' w:firstLine="' + IntToStr(Para.Indent.FirstLine) + '"'
          else if Para.Indent.FirstLine < 0 then
            IndentAttrs := IndentAttrs + ' w:hanging="' + IntToStr(-Para.Indent.FirstLine) + '"';
          Body := Body + '<w:ind' + IndentAttrs + '/>';
        end;
        Body := Body + GenerateAlignmentXml(Para.Alignment);
        Body := Body + '</w:pPr>';
      end;

      for var J := 0 to Para.RunCount - 1 do
      begin
        var Run := Para.Runs[J];
        var WordRun := Run as TWordRun;
        var RunText := Run.Text;
        var HasHyperlink := Run.Hyperlink <> '';

        if WordRun.HasImage then
        begin
          Inc(ImageIndex);
          Body := Body + '<w:r>' + GenerateDrawingXml(WordRun, ImageIndex, ImageIdOffset) + '</w:r>';
        end
        else if RunText = sLineBreak then
          Body := Body + '<w:r><w:br/></w:r>'
        else if RunText = #9 then
          Body := Body + '<w:r><w:tab/></w:r>'
        else if RunText = #12 then
          Body := Body + '<w:r><w:br w:type="page"/></w:r>'
        else
        begin
          if HasHyperlink then
            Body := Body + '<w:hyperlink r:id="rId' + IntToStr(HyperlinkIds[Run.Hyperlink] + HyperlinkIdOffset) + '">';

          Body := Body + '<w:r>';
          Body := Body + GenerateRunPropertiesXml(Run.FontName, Run.Bold, Run.Italic, Run.Underline,
                                                  Run.FontSize, Run.FontColor);
          Body := Body + '<w:t xml:space="preserve">' + TXml.Escape(RunText) + '</w:t></w:r>';

          if HasHyperlink then
            Body := Body + '</w:hyperlink>';
        end;
      end;

      Body := Body + '</w:p>';
    end;

    // Tables anchored at or after the last paragraph, then the closing paragraph
    // that Word expects after a table at the end of the body.
    Body := Body + GenerateTablesAt(FContent.Paragraphs.Count, True);

    var SectPr := '';
    var NeedSectPr := (FContent.PageOrientation = TPageOrientation.Landscape) or
       (FContent.PageMargins.Top > 0) or (FContent.PageMargins.Bottom > 0) or
       (FContent.PageMargins.Left > 0) or (FContent.PageMargins.Right > 0) or
       HasHeader or HasFooter;

    if NeedSectPr then
    begin
      SectPr := '<w:sectPr>';

      var HeaderFooterRelId := 1;
      if HasListParagraphs then
        Inc(HeaderFooterRelId);

      if HasHeader then
      begin
        SectPr := SectPr + '<w:headerReference w:type="default" r:id="rId' + IntToStr(HeaderFooterRelId) + '"/>';
        Inc(HeaderFooterRelId);
      end;

      if HasFooter then
        SectPr := SectPr + '<w:footerReference w:type="default" r:id="rId' + IntToStr(HeaderFooterRelId) + '"/>';

      if FContent.PageOrientation = TPageOrientation.Landscape then
        SectPr := SectPr + '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>'
      else if NeedSectPr then
        SectPr := SectPr + '<w:pgSz w:w="12240" w:h="15840"/>';

      if (FContent.PageMargins.Top > 0) or (FContent.PageMargins.Bottom > 0) or
         (FContent.PageMargins.Left > 0) or (FContent.PageMargins.Right > 0) then
      begin
        SectPr := SectPr + '<w:pgMar w:top="' + IntToStr(FContent.PageMargins.Top) + '" ' +
          'w:bottom="' + IntToStr(FContent.PageMargins.Bottom) + '" ' +
          'w:left="' + IntToStr(FContent.PageMargins.Left) + '" ' +
          'w:right="' + IntToStr(FContent.PageMargins.Right) + '"/>';
      end;
      SectPr := SectPr + '</w:sectPr>';
    end;

    Result :=
      XmlDeclaration + sLineBreak +
      '<w:document xmlns:w="' + WordprocessingNs + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' + Body + SectPr + '</w:body>' +
      '</w:document>';
  finally
    HyperlinkIds.Free;
    Hyperlinks.Free;
    Images.Free;
  end;
end;

procedure TWordDocumentWriter.WriteParts(const Zip: TZipFile);
begin
  var ContentTypesXml := GenerateContentTypesXml;
  var RelsXml := GenerateRootRelsXml;
  var DocumentXml := GenerateDocumentXml;
  var DocumentRelsXml := GenerateDocumentRelsXml;

  Zip.Add(TEncoding.UTF8.GetBytes(ContentTypesXml), '[Content_Types].xml');
  Zip.Add(TEncoding.UTF8.GetBytes(RelsXml), PartRootRels);
  Zip.Add(TEncoding.UTF8.GetBytes(DocumentXml), 'word/document.xml');
  Zip.Add(TEncoding.UTF8.GetBytes(DocumentRelsXml), PartDocumentRels);
  Zip.Add(TEncoding.UTF8.GetBytes(GenerateSettingsXml), PartSettings);

  if HasListParagraphs then
    Zip.Add(TEncoding.UTF8.GetBytes(GenerateNumberingXml), 'word/numbering.xml');

  if HasHeader then
    Zip.Add(TEncoding.UTF8.GetBytes(GenerateHeaderXml), 'word/header1.xml');

  if HasFooter then
    Zip.Add(TEncoding.UTF8.GetBytes(GenerateFooterXml), 'word/footer1.xml');

  var Images := CollectImages;
  try
    for var Idx := 0 to Images.Count - 1 do
    begin
      var Img := Images[Idx].GetImage;
      var MediaPath := 'word/media/image' + IntToStr(Idx + 1) + '.' + GetImageExtension(Img);
      Zip.Add(Img.Data, MediaPath);
    end;
  finally
    Images.Free;
  end;
end;

function TWordDocumentWriter.HasHeader: Boolean;
begin
  Result := (FContent.Header.Text <> '') or FContent.Header.ShowPageNumber;
end;

function TWordDocumentWriter.HasFooter: Boolean;
begin
  Result := (FContent.Footer.Text <> '') or FContent.Footer.ShowPageNumber;
end;

// A box round a paragraph: the same line on all four sides, Space points from
// the text. Word draws one box round consecutive paragraphs that carry the same
// border, and no line between them.
function TWordDocumentWriter.GenerateParagraphBorderXml(const Border: TTableBorder; Space: Integer): string;
begin
  Result := '<w:pBdr>';
  for var Side in ['w:top', 'w:left', 'w:bottom', 'w:right'] do
    Result := Result + GenerateBorderXml(Side, Border, Space);
  Result := Result + '</w:pBdr>';
end;

function TWordDocumentWriter.GenerateTablesAt(const ParagraphIndex: Integer; const IsEndOfBody: Boolean): string;
begin
  // A table is written before the paragraph at its anchor index. The tables at
  // the end of the body are those anchored at or after the paragraph count.
  var Matching := TList<IWordTable>.Create;
  try
    for var Table in FContent.Tables do
    begin
      var Anchor := (Table as TWordTable).AnchorIndex;
      if (Anchor = ParagraphIndex) or (IsEndOfBody and (Anchor > ParagraphIndex)) then
        Matching.Add(Table);
    end;

    Result := '';
    for var I := 0 to Matching.Count - 1 do
    begin
      Result := Result + GenerateTableXml(Matching[I]);
      // Word merges two tables with nothing between them, and wants a paragraph
      // after a table that ends the body.
      if (I < Matching.Count - 1) or IsEndOfBody then
        Result := Result + '<w:p/>';
    end;
  finally
    Matching.Free;
  end;
end;

function TWordDocumentWriter.GenerateTableXml(const Table: IWordTable): string;
begin
  var WordTable := Table as TWordTable;
  Result := '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>';

  var Borders := WordTable.GetBorders;
  const HasBorders = (Borders.Top.Style <> TBorderStyle.None) or
                     (Borders.Bottom.Style <> TBorderStyle.None) or
                     (Borders.Left.Style <> TBorderStyle.None) or
                     (Borders.Right.Style <> TBorderStyle.None) or
                     (Borders.InsideH.Style <> TBorderStyle.None) or
                     (Borders.InsideV.Style <> TBorderStyle.None);
  if HasBorders then
  begin
    // All six sides are written, a side with no border as "nil". A side left
    // out is not the same to every viewer: some draw the outer border's line on
    // the inside edges when insideH and insideV are missing.
    Result := Result + '<w:tblBorders>';
    Result := Result + GenerateBorderXml('w:top', Borders.Top);
    Result := Result + GenerateBorderXml('w:left', Borders.Left);
    Result := Result + GenerateBorderXml('w:bottom', Borders.Bottom);
    Result := Result + GenerateBorderXml('w:right', Borders.Right);
    Result := Result + GenerateBorderXml('w:insideH', Borders.InsideH);
    Result := Result + GenerateBorderXml('w:insideV', Borders.InsideV);
    Result := Result + '</w:tblBorders>';
  end;
  Result := Result + '</w:tblPr>';

  const TableGridXml = GenerateTableGridXml(WordTable);
  Result := Result + TableGridXml;

  for var R := 0 to Table.RowCount - 1 do
  begin
    Result := Result + '<w:tr>';

    const IsHeaderRow = R < WordTable.GetHeaderRows;
    if IsHeaderRow or WordTable.GetKeepRowsIntact then
    begin
      Result := Result + '<w:trPr>';
      if WordTable.GetKeepRowsIntact then
        Result := Result + '<w:cantSplit/>';
      if IsHeaderRow then
        Result := Result + '<w:tblHeader/>';
      Result := Result + '</w:trPr>';
    end;

    for var C := 0 to Table.ColCount - 1 do
    begin
      var WordCell := Table.Cells[R, C] as TWordTableCell;
      Result := Result + '<w:tc>';

      const HasCellPr = (WordCell.GetShading <> '') or (WordCell.GetWidth > 0);
      if HasCellPr then
      begin
        Result := Result + '<w:tcPr>';
        if WordCell.GetWidth > 0 then
          Result := Result + '<w:tcW w:w="' + IntToStr(WordCell.GetWidth) + '" w:type="dxa"/>';
        if WordCell.GetShading <> '' then
          Result := Result + '<w:shd w:val="clear" w:fill="' + TXml.Escape(WordCell.GetShading) + '"/>';
        Result := Result + '</w:tcPr>';
      end;

      Result := Result + GenerateCellParagraphXml(WordCell);
      Result := Result + '</w:tc>';
    end;
    Result := Result + '</w:tr>';
  end;

  Result := Result + '</w:tbl>';
end;

// The schema requires the grid, with a column for every column of the table,
// also when no width is set.
function TWordDocumentWriter.GenerateTableGridXml(const Table: TWordTable): string;
begin
  const ColumnWidths = Table.GetColumnWidths;

  Result := TableGridStartXml;
  for var Column := 0 to Table.GetColCount - 1 do
  begin
    const HasWidth = (Column < Length(ColumnWidths));
    if HasWidth then
      Result := Result + Format(GridColumnWithWidthXmlFormat, [ColumnWidths[Column]])
    else
      Result := Result + GridColumnXml;
  end;
  Result := Result + TableGridEndXml;
end;

function TWordDocumentWriter.GenerateCellParagraphXml(const Cell: TWordTableCell): string;
begin
  // No space before or after: a cell is not a body paragraph, and without it
  // a viewer that applies its own paragraph spacing makes every row taller.
  Result := '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>';

  Result := Result + GenerateAlignmentXml(Cell.GetAlignment) + '</w:pPr>';

  Result := Result + '<w:r>';
  Result := Result + GenerateRunPropertiesXml(Cell.GetFontName, Cell.GetBold, Cell.GetItalic, False,
                                              Cell.GetFontSize, Cell.GetFontColor);
  Result := Result + '<w:t xml:space="preserve">' + TXml.Escape(Cell.GetText) + '</w:t></w:r></w:p>';
end;

function TWordDocumentWriter.GenerateHeaderFooterParagraphsXml(const Part: IWordHeaderFooter): string;
begin
  Result := '';
  if Part.Text <> '' then
    Result := Result + '<w:p><w:r><w:t>' + TXml.Escape(Part.Text) + '</w:t></w:r></w:p>';

  if Part.ShowPageNumber then
  begin
    const PageNumberXml = TWordPageNumberParagraph.BuildXml(Part.PageNumberFormat);
    Result := Result + PageNumberXml;
  end;
end;

// The run properties of body text and of table cells. The elements are in the
// order the schema gives them: rFonts, b, i, color, sz, u.
function TWordDocumentWriter.GenerateRunPropertiesXml(const FontName: string;
  const Bold, Italic, Underline: Boolean; const FontSize: Integer; const FontColor: string): string;
begin
  Result := '';
  if FontName <> '' then
    Result := Result + '<w:rFonts w:ascii="' + TXml.Escape(FontName) + '" w:hAnsi="' + TXml.Escape(FontName) + '"/>';
  if Bold then
    Result := Result + '<w:b/>';
  if Italic then
    Result := Result + '<w:i/>';
  if FontColor <> '' then
    Result := Result + '<w:color w:val="' + TXml.Escape(FontColor) + '"/>';
  if FontSize > 0 then
    Result := Result + '<w:sz w:val="' + IntToStr(FontSize) + '"/>';
  if Underline then
    Result := Result + '<w:u w:val="single"/>';

  if Result <> '' then
    Result := '<w:rPr>' + Result + '</w:rPr>';
end;

function TWordDocumentWriter.GenerateAlignmentXml(const Alignment: TParagraphAlignment): string;
begin
  case Alignment of
    TParagraphAlignment.Center: Result := '<w:jc w:val="center"/>';
    TParagraphAlignment.Right: Result := '<w:jc w:val="right"/>';
    TParagraphAlignment.Justify: Result := '<w:jc w:val="both"/>';
  else
    Result := '';
  end;
end;

function TWordDocumentWriter.GenerateBorderXml(const ElementName: string; const Border: TTableBorder): string;
begin
  const Attributes = GenerateBorderAttributesXml(Border);
  Result := Format(BorderXmlFormat, [ElementName, Attributes]);
end;

// A side without a line has no distance to keep from the text.
function TWordDocumentWriter.GenerateBorderXml(const ElementName: string; const Border: TTableBorder; const Space: Integer): string;
begin
  const HasLine = (Border.Style <> TBorderStyle.None);
  if not HasLine then
  begin
    Result := GenerateBorderXml(ElementName, Border);
    Exit;
  end;

  const Attributes = GenerateBorderAttributesXml(Border);
  Result := Format(SpacedBorderXmlFormat, [ElementName, Attributes, Space]);
end;

function TWordDocumentWriter.GenerateBorderAttributesXml(const Border: TTableBorder): string;
begin
  var StyleValue: string;
  case Border.Style of
    TBorderStyle.None   : StyleValue := 'nil';
    TBorderStyle.Single : StyleValue := 'single';
    TBorderStyle.Double : StyleValue := 'double';
    TBorderStyle.Dashed : StyleValue := 'dashed';
    TBorderStyle.Dotted : StyleValue := 'dotted';
    TBorderStyle.Thick  : StyleValue := 'thick';
  else
    raise EWordDocumentException.CreateFmt(UnsupportedBorderStyleMessage, [Ord(Border.Style)]);
  end;

  Result := Format(BorderStyleAttributeFormat, [StyleValue]);

  const HasLine = (Border.Style <> TBorderStyle.None);
  if not HasLine then
    Exit;

  Result := Result + Format(BorderWidthAttributeFormat, [Border.Width]);

  const HasColor = (Border.Color <> '');
  if HasColor then
    Result := Result + Format(BorderColorAttributeFormat, [TXml.Escape(Border.Color)]);
end;

function TWordDocumentWriter.CollectImages: TList<TWordRun>;
begin
  Result := TList<TWordRun>.Create;
  for var Para in FContent.Paragraphs do
  begin
    for var RunIndex := 0 to Para.RunCount - 1 do
    begin
      var Run := Para.Runs[RunIndex];
      var WordRun := Run as TWordRun;
      if WordRun.HasImage then
        Result.Add(WordRun);
    end;
  end;
end;

// The extension an image part is written with: lower case, letters and digits
// only, because it becomes part of a part name and of attribute values.
function TWordDocumentWriter.GetImageExtension(const Image: TWordImage): string;
begin
  Result := '';
  for var Character in LowerCase(Image.Extension) do
  begin
    const IsPlain = CharInSet(Character, ['a'..'z', '0'..'9']);
    if IsPlain then
      Result := Result + Character;
  end;

  if Result.IsEmpty then
    Result := UnknownImageExtension;
end;

function TWordDocumentWriter.GetImageContentType(const Extension: string): string;
begin
  const LowerExtension = LowerCase(Extension);

  for var Index := Low(ImageExtensions) to High(ImageExtensions) do
  begin
    const IsMatch = (ImageExtensions[Index] = LowerExtension);
    if IsMatch then
      Exit(ImageContentTypes[Index]);
  end;

  Result := DefaultImageContentType;
end;

function TWordDocumentWriter.GenerateDrawingXml(const ImageRun: TWordRun; ImageIndex: Integer; RelIdOffset: Integer): string;
begin
  var Img := ImageRun.GetImage;
  var RelId := 'rId' + IntToStr(ImageIndex + RelIdOffset);
  var ImgName := 'Image ' + IntToStr(ImageIndex);
  var CxStr := IntToStr(Img.Width);
  var CyStr := IntToStr(Img.Height);

  Result :=
    '<w:drawing>' +
      '<wp:inline xmlns:wp="' + WpDrawingNs + '" distT="0" distB="0" distL="0" distR="0">' +
        '<wp:extent cx="' + CxStr + '" cy="' + CyStr + '"/>' +
        '<wp:docPr id="' + IntToStr(ImageIndex) + '" name="' + ImgName + '"/>' +
        '<a:graphic xmlns:a="' + DrawingNs + '">' +
          '<a:graphicData uri="' + PictureNs + '">' +
            '<pic:pic xmlns:pic="' + PictureNs + '">' +
              '<pic:nvPicPr>' +
                '<pic:cNvPr id="' + IntToStr(ImageIndex) + '" name="' + ImgName + '"/>' +
                '<pic:cNvPicPr/>' +
              '</pic:nvPicPr>' +
              '<pic:blipFill>' +
                '<a:blip xmlns:r="' + NsOfficeDocumentRelationships + '" r:embed="' + RelId + '"/>' +
                '<a:stretch><a:fillRect/></a:stretch>' +
              '</pic:blipFill>' +
              '<pic:spPr>' +
                '<a:xfrm>' +
                  '<a:off x="0" y="0"/>' +
                  '<a:ext cx="' + CxStr + '" cy="' + CyStr + '"/>' +
                '</a:xfrm>' +
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
              '</pic:spPr>' +
            '</pic:pic>' +
          '</a:graphicData>' +
        '</a:graphic>' +
      '</wp:inline>' +
    '</w:drawing>';
end;

function TWordDocumentWriter.GenerateHeaderXml: string;
begin
  Result :=
    XmlDeclaration + sLineBreak +
    '<w:hdr xmlns:w="' + WordprocessingNs + '">' +
    GenerateHeaderFooterParagraphsXml(FContent.Header) +
    '</w:hdr>';
end;

function TWordDocumentWriter.GenerateFooterXml: string;
begin
  Result :=
    XmlDeclaration + sLineBreak +
    '<w:ftr xmlns:w="' + WordprocessingNs + '">' +
    GenerateHeaderFooterParagraphsXml(FContent.Footer) +
    '</w:ftr>';
end;

end.
