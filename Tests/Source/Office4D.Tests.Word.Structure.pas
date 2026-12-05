unit Office4D.Tests.Word.Structure;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Word;

type
  /// <summary>
  /// The document structure a reader of books needs: body order with tables,
  /// outline levels through styles.xml, list kinds through numbering.xml, and
  /// the writer's heading styles read back. Each test writes the smallest
  /// package that states the construct it is about.
  /// </summary>
  [TestFixture]
  TWordStructureTests = class
  private
    FDoc: IWordDocument;
    FTempFile: string;

    procedure LoadParts(const BodyXml, StylesXml, NumberingXml: string);
    function StyleXml(const StyleId, Name, BasedOn, ParagraphProperties: string): string;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Body_ParagraphTableParagraph_KeepsDocumentOrder;

    [Test]
    procedure Body_TableCellParagraphs_AreNotBodyParagraphs;

    [Test]
    procedure OutlineLevel_StyleBasedOnHeading_InheritsLevel;

    [Test]
    procedure OutlineLevel_StyleStatingBodyLevel_IsBodyText;

    [Test]
    procedure OutlineLevel_BuiltInHeadingNameWithoutOutlineLevel_IsHeading;

    [Test]
    procedure OutlineLevel_DirectOutlineLevel_WinsOverStyle;

    [Test]
    procedure OutlineLevel_HeadingIdWithoutStylesPart_IsHeading;

    [Test]
    procedure OutlineLevel_DefaultStyle_IsBodyText;

    [Test]
    procedure ListStyle_NumberingPart_DecidesKindPerNumId;

    [Test]
    procedure ListStyle_LevelOverride_WinsOverAbstractLevel;

    [Test]
    procedure ListStyle_NumberingFromParagraphStyle_IsList;

    [Test]
    procedure ListLevel_SecondLevelItem_ReadsLevel;

    [Test]
    procedure Write_HeadingStyles_ReadBackWithOutlineLevels;

    [Test]
    procedure Write_TableBetweenParagraphs_KeepsBodyOrder;

    [Test]
    procedure Write_HeadingStyle_WritesStylesPart;

    [Test]
    procedure Text_TableBetweenParagraphs_IncludesCellTextInOrder;

    [Test]
    procedure TrackedFormatChange_OldProperties_AreIgnored;
  end;

implementation

uses
  System.Zip,
  Office4D.Tests.PackageBuilder;

const
  XmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  RelationshipsNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
  OfficeRelationshipsNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  ContentTypesXml =
    XmlDeclaration +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ' +
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>';

  RootRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + OfficeRelationshipsNs + '/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>';

  DocumentRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId7" Type="' + OfficeRelationshipsNs + '/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId8" Type="' + OfficeRelationshipsNs + '/numbering" Target="numbering.xml"/>' +
    '</Relationships>';

  DocumentFormat =
    XmlDeclaration +
    '<w:document xmlns:w="' + WordNs + '"><w:body>%s</w:body></w:document>';

  StylesFormat = XmlDeclaration + '<w:styles xmlns:w="' + WordNs + '">%s</w:styles>';
  NumberingFormat = XmlDeclaration + '<w:numbering xmlns:w="' + WordNs + '">%s</w:numbering>';

  NormalStyle = '<w:style w:type="paragraph" w:default="1" w:styleId="Standaard"><w:name w:val="Normal"/></w:style>';
  DutchHeading1 = '<w:style w:type="paragraph" w:styleId="Kop1"><w:name w:val="heading 1"/>' +
                  '<w:basedOn w:val="Standaard"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';

  BulletAndDecimalNumbering =
    '<w:abstractNum w:abstractNumId="10"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>' +
    '<w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="11"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>' +
    '<w:num w:numId="2"><w:abstractNumId w:val="11"/></w:num>' +
    '<w:num w:numId="3"><w:abstractNumId w:val="10"/>' +
    '<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:lvlOverride></w:num>';

{ TWordStructureTests }

procedure TWordStructureTests.Setup;
begin
  FDoc := TWordDocumentFactory.CreateDocument;
  FTempFile := TPath.Combine(TPath.GetTempPath, 'structure_test_' + TGUID.NewGuid.ToString + '.docx');
end;

procedure TWordStructureTests.TearDown;
begin
  FDoc := nil;
  if TFile.Exists(FTempFile) then
    TFile.Delete(FTempFile);
end;

procedure TWordStructureTests.LoadParts(const BodyXml, StylesXml, NumberingXml: string);
begin
  var Parts: TArray<TTestPart> := [
    TTestPart.Create('[Content_Types].xml', ContentTypesXml),
    TTestPart.Create('_rels/.rels', RootRelsXml),
    TTestPart.Create('word/document.xml', Format(DocumentFormat, [BodyXml]))
  ];

  const HasExtraParts = ((StylesXml <> '') or (NumberingXml <> ''));
  if HasExtraParts then
    Parts := Parts + [TTestPart.Create('word/_rels/document.xml.rels', DocumentRelsXml)];
  if StylesXml <> '' then
    Parts := Parts + [TTestPart.Create('word/styles.xml', Format(StylesFormat, [StylesXml]))];
  if NumberingXml <> '' then
    Parts := Parts + [TTestPart.Create('word/numbering.xml', Format(NumberingFormat, [NumberingXml]))];

  TTestPackage.WriteParts(FTempFile, Parts);
  FDoc.LoadFromFile(FTempFile);
end;

function TWordStructureTests.StyleXml(const StyleId, Name, BasedOn, ParagraphProperties: string): string;
begin
  Result := Format('<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/><w:basedOn w:val="%s"/>' +
                   '<w:pPr>%s</w:pPr></w:style>',
                   [StyleId, Name, BasedOn, ParagraphProperties]);
end;

procedure TWordStructureTests.Body_ParagraphTableParagraph_KeepsDocumentOrder;
begin
  LoadParts('<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
            '<w:p><w:r><w:t>After</w:t></w:r></w:p>', '', '');

  const Body = FDoc.Body;

  Assert.AreEqual<Int64>(3, Length(Body));
  Assert.AreEqual(Ord(TWordBodyItemKind.Paragraph), Ord(Body[0].Kind));
  Assert.AreEqual('Before', Body[0].Paragraph.Text);
  Assert.AreEqual(Ord(TWordBodyItemKind.Table), Ord(Body[1].Kind));
  Assert.AreEqual('Cell', Body[1].Table.Cells[0, 0].Text);
  Assert.AreEqual('After', Body[2].Paragraph.Text);
end;

procedure TWordStructureTests.Body_TableCellParagraphs_AreNotBodyParagraphs;
begin
  LoadParts('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Line one</w:t></w:r></w:p><w:p><w:r><w:t>Line two</w:t></w:r></w:p></w:tc>' +
            '<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>' +
            '<w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', '', '');

  Assert.AreEqual(0, FDoc.ParagraphCount);
  Assert.AreEqual(1, FDoc.TableCount);
  Assert.AreEqual(2, FDoc.Tables[0].RowCount);
  Assert.AreEqual(2, FDoc.Tables[0].ColCount);
  Assert.AreEqual('Line one' + sLineBreak + 'Line two', FDoc.Tables[0].Cells[0, 0].Text);
  Assert.AreEqual('', FDoc.Tables[0].Cells[1, 1].Text);
end;

procedure TWordStructureTests.Text_TableBetweenParagraphs_IncludesCellTextInOrder;
begin
  LoadParts('<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
            '<w:p><w:r><w:t>After</w:t></w:r></w:p>', '', '');

  const Expected = string.Join(sLineBreak, ['Before', 'A', 'B', 'After', '']);
  Assert.AreEqual(Expected, FDoc.Text);
end;

procedure TWordStructureTests.TrackedFormatChange_OldProperties_AreIgnored;
begin
  LoadParts('<w:p><w:pPr><w:pPrChange w:id="1" w:author="Auteur" w:date="2026-01-01T00:00:00Z">' +
            '<w:pPr><w:pStyle w:val="Kop1"/><w:outlineLvl w:val="0"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>' +
            '</w:pPrChange></w:pPr><w:r><w:t>Gewone tekst</w:t></w:r></w:p>',
            NormalStyle + DutchHeading1, BulletAndDecimalNumbering);

  const Paragraph = FDoc.Paragraphs[0];
  Assert.AreEqual('', Paragraph.StyleId);
  Assert.AreEqual(-1, Paragraph.OutlineLevel);
  Assert.AreEqual(Ord(TListStyle.None), Ord(Paragraph.ListStyle));
end;

procedure TWordStructureTests.OutlineLevel_StyleBasedOnHeading_InheritsLevel;
begin
  const ChapterStyle = StyleXml('Hoofdstuk', 'Hoofdstuk', 'Kop1', '');
  LoadParts('<w:p><w:pPr><w:pStyle w:val="Hoofdstuk"/></w:pPr><w:r><w:t>Chapter</w:t></w:r></w:p>',
            NormalStyle + DutchHeading1 + ChapterStyle, '');

  Assert.AreEqual(0, FDoc.Paragraphs[0].OutlineLevel);
end;

procedure TWordStructureTests.OutlineLevel_StyleStatingBodyLevel_IsBodyText;
begin
  const PlainStyle = StyleXml('GeenKop', 'Geen kop', 'Kop1', '<w:outlineLvl w:val="9"/>');
  LoadParts('<w:p><w:pPr><w:pStyle w:val="GeenKop"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>',
            NormalStyle + DutchHeading1 + PlainStyle, '');

  Assert.AreEqual(-1, FDoc.Paragraphs[0].OutlineLevel);
end;

procedure TWordStructureTests.OutlineLevel_BuiltInHeadingNameWithoutOutlineLevel_IsHeading;
begin
  const Heading = StyleXml('Kop3', 'heading 3', 'Standaard', '');
  LoadParts('<w:p><w:pPr><w:pStyle w:val="Kop3"/></w:pPr><w:r><w:t>Section</w:t></w:r></w:p>',
            NormalStyle + Heading, '');

  Assert.AreEqual(2, FDoc.Paragraphs[0].OutlineLevel);
end;

procedure TWordStructureTests.OutlineLevel_DirectOutlineLevel_WinsOverStyle;
begin
  LoadParts('<w:p><w:pPr><w:pStyle w:val="Kop1"/><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>',
            NormalStyle + DutchHeading1, '');

  Assert.AreEqual(1, FDoc.Paragraphs[0].OutlineLevel);
end;

procedure TWordStructureTests.OutlineLevel_HeadingIdWithoutStylesPart_IsHeading;
begin
  LoadParts('<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>', '', '');

  Assert.AreEqual(1, FDoc.Paragraphs[0].OutlineLevel);
end;

procedure TWordStructureTests.OutlineLevel_DefaultStyle_IsBodyText;
begin
  LoadParts('<w:p><w:r><w:t>Text</w:t></w:r></w:p>', NormalStyle + DutchHeading1, '');

  Assert.AreEqual(-1, FDoc.Paragraphs[0].OutlineLevel);
  Assert.AreEqual('', FDoc.Paragraphs[0].StyleId);
end;

procedure TWordStructureTests.ListStyle_NumberingPart_DecidesKindPerNumId;
begin
  LoadParts('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>' +
            '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Dot</w:t></w:r></w:p>',
            '', BulletAndDecimalNumbering);

  Assert.AreEqual(Ord(TListStyle.Numbered), Ord(FDoc.Paragraphs[0].ListStyle));
  Assert.AreEqual(Ord(TListStyle.Bullet), Ord(FDoc.Paragraphs[1].ListStyle));
end;

procedure TWordStructureTests.ListStyle_LevelOverride_WinsOverAbstractLevel;
begin
  LoadParts('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Dot</w:t></w:r></w:p>',
            '', BulletAndDecimalNumbering);

  Assert.AreEqual(Ord(TListStyle.Bullet), Ord(FDoc.Paragraphs[0].ListStyle));
end;

procedure TWordStructureTests.ListStyle_NumberingFromParagraphStyle_IsList;
begin
  const ListStyle = StyleXml('LijstOpsomming', 'List Bullet', 'Standaard',
                             '<w:numPr><w:numId w:val="2"/></w:numPr>');
  LoadParts('<w:p><w:pPr><w:pStyle w:val="LijstOpsomming"/></w:pPr><w:r><w:t>Dot</w:t></w:r></w:p>',
            NormalStyle + ListStyle, BulletAndDecimalNumbering);

  Assert.AreEqual(Ord(TListStyle.Bullet), Ord(FDoc.Paragraphs[0].ListStyle));
end;

procedure TWordStructureTests.ListLevel_SecondLevelItem_ReadsLevel;
begin
  LoadParts('<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Sub</w:t></w:r></w:p>',
            '', BulletAndDecimalNumbering);

  Assert.AreEqual(1, FDoc.Paragraphs[0].ListLevel);
  Assert.AreEqual(Ord(TListStyle.Bullet), Ord(FDoc.Paragraphs[0].ListStyle));
end;

procedure TWordStructureTests.Write_HeadingStyles_ReadBackWithOutlineLevels;
begin
  FDoc.AddParagraph.AddRun('Chapter');
  FDoc.Paragraphs[0].StyleId := TWordStyleId.Heading1;
  FDoc.AddParagraph.AddRun('Section');
  FDoc.Paragraphs[1].StyleId := TWordStyleId.Heading2;
  FDoc.AddParagraph.AddRun('Body');
  FDoc.SaveToFile(FTempFile);

  const ReadBack = TWordDocumentFactory.CreateDocument;
  ReadBack.LoadFromFile(FTempFile);

  Assert.AreEqual(TWordStyleId.Heading1, ReadBack.Paragraphs[0].StyleId);
  Assert.AreEqual(0, ReadBack.Paragraphs[0].OutlineLevel);
  Assert.AreEqual(1, ReadBack.Paragraphs[1].OutlineLevel);
  Assert.AreEqual(-1, ReadBack.Paragraphs[2].OutlineLevel);
end;

procedure TWordStructureTests.Write_TableBetweenParagraphs_KeepsBodyOrder;
begin
  FDoc.AddParagraph.AddRun('Before');
  FDoc.AddTable(1, 1).Cells[0, 0].Text := 'Cell';
  FDoc.AddParagraph.AddRun('After');
  FDoc.SaveToFile(FTempFile);

  const ReadBack = TWordDocumentFactory.CreateDocument;
  ReadBack.LoadFromFile(FTempFile);
  const Body = ReadBack.Body;

  Assert.AreEqual<Int64>(3, Length(Body));
  Assert.AreEqual('Before', Body[0].Paragraph.Text);
  Assert.AreEqual('Cell', Body[1].Table.Cells[0, 0].Text);
  Assert.AreEqual('After', Body[2].Paragraph.Text);
end;

procedure TWordStructureTests.Write_HeadingStyle_WritesStylesPart;
begin
  FDoc.AddParagraph.AddRun('Chapter');
  FDoc.Paragraphs[0].StyleId := TWordStyleId.Heading1;
  FDoc.SaveToFile(FTempFile);

  var Zip := TZipFile.Create;
  try
    Zip.Open(FTempFile, zmRead);
    var DocumentBytes: TBytes;
    Zip.Read('word/document.xml', DocumentBytes);
    var StylesBytes: TBytes;
    Zip.Read('word/styles.xml', StylesBytes);
    var RelsBytes: TBytes;
    Zip.Read('word/_rels/document.xml.rels', RelsBytes);

    const DocumentXml = TEncoding.UTF8.GetString(DocumentBytes);
    const StylesXml = TEncoding.UTF8.GetString(StylesBytes);
    const RelsXml = TEncoding.UTF8.GetString(RelsBytes);

    Assert.Contains(DocumentXml, '<w:pPr><w:pStyle w:val="Heading1"/>');
    Assert.Contains(StylesXml, 'w:styleId="Heading1"><w:name w:val="heading 1"/>');
    Assert.Contains(StylesXml, '<w:outlineLvl w:val="0"/>');
    Assert.Contains(RelsXml, 'Target="styles.xml"');
  finally
    Zip.Free;
  end;
end;

end.
