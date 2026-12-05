unit Office4D.Tests.PackageBuilder;

interface

type
  /// <summary>
  /// One part of a package written by TTestPackage.WriteParts: its name in the
  /// package and its XML, exactly as the test wants a reader to meet it.
  /// </summary>
  TTestPart = record
  public
    Name: string;
    Content: string;

    class function Create(const Name, Content: string): TTestPart; static;
  end;

  /// <summary>
  /// A one-slide deck with its slide layout, slide master and theme, each
  /// stated as the XML a test cares about; Create fills in a plain Office
  /// colour map, no backgrounds and no text styles. Shapes go inside the
  /// p:spTree of their part, backgrounds are p:bg elements, the attributes
  /// land on the part's root element.
  /// </summary>
  TTestDeck = record
  public
    SlideShapes: string;
    SlideBackground: string;
    SlideAttributes: string;
    SlideColorMapOverride: string;
    LayoutShapes: string;
    LayoutBackground: string;
    LayoutAttributes: string;
    LayoutColorMapOverride: string;
    MasterShapes: string;
    MasterBackground: string;
    MasterColorMap: string;
    MasterTextStyles: string;
    DefaultTextStyle: string;
    TableStyles: string;

    class function Create: TTestDeck; static;
  end;

  /// <summary>
  /// Writes the smallest package a reader accepts around a piece of body XML,
  /// so a test can state the construct it is about and nothing else. What the
  /// test cares about is the XML it passes in; everything else here is the
  /// wrapping an OPC package needs to be openable at all.
  /// </summary>
  TTestPackage = record
  public
    /// Writes a .docx whose w:body holds BodyXml.
    class procedure WriteDocx(const FileName, BodyXml: string); static;

    /// Writes a single slide .pptx whose p:spTree holds SlideXml.
    class procedure WritePptx(const FileName, SlideXml: string); static;

    /// Writes a single slide .pptx whose p:spTree holds SlideXml and whose
    /// notes page holds NotesShapesXml.
    class procedure WritePptxWithNotes(const FileName, SlideXml, NotesShapesXml: string); static;

    /// Writes a single sheet .xlsx whose sheetData holds SheetDataXml.
    class procedure WriteXlsx(const FileName, SheetDataXml: string); static;

    /// Writes a package holding exactly Parts, so a test controls every part,
    /// including how a particular writing tool shapes its XML.
    class procedure WriteParts(const FileName: string; const Parts: TArray<TTestPart>); static;

    /// Writes Deck as a .pptx: one 16:9 slide on a layout, a master and a
    /// theme with the Office colours, major font "Major Font" and minor font
    /// "Minor Font".
    class procedure WriteDeck(const FileName: string; const Deck: TTestDeck); static;
  end;

implementation

uses
  System.SysUtils,
  System.Zip;

const
  RelationshipsNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
  ContentTypesNs = 'http://schemas.openxmlformats.org/package/2006/content-types';
  RelTypeOfficeDocument = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
  RelTypeSlide = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
  RelTypeWorksheet = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
  RelTypeNotesSlide = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide';

  XmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

  DocxContentTypesXml =
    XmlDeclaration +
    '<Types xmlns="' + ContentTypesNs + '">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ' +
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>';

  DocxRootRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeOfficeDocument + '" Target="word/document.xml"/>' +
    '</Relationships>';

  DocumentPrefix =
    XmlDeclaration +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ' +
    'xmlns:v="urn:schemas-microsoft-com:vml"><w:body>';

  DocumentSuffix = '</w:body></w:document>';

  PptxContentTypesXml =
    XmlDeclaration +
    '<Types xmlns="' + ContentTypesNs + '">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/ppt/presentation.xml" ' +
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
    '<Override PartName="/ppt/slides/slide1.xml" ' +
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
    '</Types>';

  PptxRootRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeOfficeDocument + '" Target="ppt/presentation.xml"/>' +
    '</Relationships>';

  PresentationXml =
    XmlDeclaration +
    '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
    '</p:presentation>';

  PresentationRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeSlide + '" Target="slides/slide1.xml"/>' +
    '</Relationships>';

  SlidePrefix =
    XmlDeclaration +
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    '<p:cSld><p:spTree>';

  SlideSuffix = '</p:spTree></p:cSld></p:sld>';

  SlideRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeNotesSlide + '" Target="../notesSlides/notesSlide1.xml"/>' +
    '</Relationships>';

  NotesPrefix =
    XmlDeclaration +
    '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:cSld><p:spTree>';

  NotesSuffix = '</p:spTree></p:cSld></p:notes>';

  XlsxContentTypesXml =
    XmlDeclaration +
    '<Types xmlns="' + ContentTypesNs + '">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ' +
    'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ' +
    'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '</Types>';

  XlsxRootRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeOfficeDocument + '" Target="xl/workbook.xml"/>' +
    '</Relationships>';

  WorkbookXml =
    XmlDeclaration +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';

  WorkbookRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeWorksheet + '" Target="worksheets/sheet1.xml"/>' +
    '</Relationships>';

  SheetPrefix =
    XmlDeclaration +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>';

  SheetSuffix = '</sheetData></worksheet>';

  NamespaceAttributes =
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
    ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

  RelTypeSlideLayout = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
  RelTypeSlideMaster = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster';
  RelTypeTheme = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
  RelTypeTableStyles = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles';

  DeckPresentationFormat =
    XmlDeclaration +
    '<p:presentation' + NamespaceAttributes + '>' +
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId2"/></p:sldMasterIdLst>' +
    '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
    '<p:sldSz cx="12192000" cy="6858000"/>' +
    '<p:defaultTextStyle>%s</p:defaultTextStyle>' +
    '</p:presentation>';

  DeckPresentationRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeSlide + '" Target="slides/slide1.xml"/>' +
    '<Relationship Id="rId2" Type="' + RelTypeSlideMaster + '" Target="slideMasters/slideMaster1.xml"/>' +
    '<Relationship Id="rId3" Type="' + RelTypeTableStyles + '" Target="tableStyles.xml"/>' +
    '</Relationships>';

  DeckSlideFormat =
    XmlDeclaration +
    '<p:sld' + NamespaceAttributes + '%s><p:cSld>%s<p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    '%s</p:spTree></p:cSld><p:clrMapOvr>%s</p:clrMapOvr></p:sld>';

  DeckSlideRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeSlideLayout + '" Target="../slideLayouts/slideLayout1.xml"/>' +
    '</Relationships>';

  DeckLayoutFormat =
    XmlDeclaration +
    '<p:sldLayout' + NamespaceAttributes + '%s><p:cSld>%s<p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    '%s</p:spTree></p:cSld><p:clrMapOvr>%s</p:clrMapOvr></p:sldLayout>';

  DeckLayoutRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeSlideMaster + '" Target="../slideMasters/slideMaster1.xml"/>' +
    '</Relationships>';

  DeckMasterFormat =
    XmlDeclaration +
    '<p:sldMaster' + NamespaceAttributes + '><p:cSld>%s<p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    '%s</p:spTree></p:cSld>%s' +
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles>%s</p:txStyles></p:sldMaster>';

  DeckMasterRelsXml =
    XmlDeclaration +
    '<Relationships xmlns="' + RelationshipsNs + '">' +
    '<Relationship Id="rId1" Type="' + RelTypeSlideLayout + '" Target="../slideLayouts/slideLayout1.xml"/>' +
    '<Relationship Id="rId2" Type="' + RelTypeTheme + '" Target="../theme/theme1.xml"/>' +
    '</Relationships>';

  DeckDefaultColorMap =
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3"' +
    ' accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';

  DeckThemeXml =
    XmlDeclaration +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements>' +
    '<a:clrScheme name="Test">' +
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2>' +
    '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
    '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>' +
    '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>' +
    '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
    '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
    '</a:clrScheme>' +
    '<a:fontScheme name="Test"><a:majorFont><a:latin typeface="Major Font"/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Minor Font"/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="Test">' +
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>' +
    '<a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:gs></a:gsLst>' +
    '<a:lin ang="5400000"/></a:gradFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements></a:theme>';

  DeckTableStylesFormat =
    XmlDeclaration +
    '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="">%s</a:tblStyleLst>';

{ TTestDeck }

class function TTestDeck.Create: TTestDeck;
begin
  Result := Default(TTestDeck);
  Result.MasterColorMap := DeckDefaultColorMap;
end;

{ TTestPart }

class function TTestPart.Create(const Name, Content: string): TTestPart;
begin
  Result.Name := Name;
  Result.Content := Content;
end;

{ TTestPackage }

class procedure TTestPackage.WriteParts(const FileName: string; const Parts: TArray<TTestPart>);
begin
  var Zip := TZipFile.Create;
  try
    Zip.Open(FileName, zmWrite);
    for var Part in Parts do
    begin
      Zip.Add(TEncoding.UTF8.GetBytes(Part.Content), Part.Name);
    end;
    Zip.Close;
  finally
    Zip.Free;
  end;
end;

class procedure TTestPackage.WriteDeck(const FileName: string; const Deck: TTestDeck);
begin
  WriteParts(FileName, [
    TTestPart.Create('[Content_Types].xml', PptxContentTypesXml),
    TTestPart.Create('_rels/.rels', PptxRootRelsXml),
    TTestPart.Create('ppt/presentation.xml', Format(DeckPresentationFormat, [Deck.DefaultTextStyle])),
    TTestPart.Create('ppt/_rels/presentation.xml.rels', DeckPresentationRelsXml),
    TTestPart.Create('ppt/slides/slide1.xml', Format(DeckSlideFormat, [Deck.SlideAttributes, Deck.SlideBackground,
                                                                      Deck.SlideShapes, Deck.SlideColorMapOverride])),
    TTestPart.Create('ppt/slides/_rels/slide1.xml.rels', DeckSlideRelsXml),
    TTestPart.Create('ppt/slideLayouts/slideLayout1.xml', Format(DeckLayoutFormat, [Deck.LayoutAttributes, Deck.LayoutBackground,
                                                                                  Deck.LayoutShapes, Deck.LayoutColorMapOverride])),
    TTestPart.Create('ppt/slideLayouts/_rels/slideLayout1.xml.rels', DeckLayoutRelsXml),
    TTestPart.Create('ppt/slideMasters/slideMaster1.xml', Format(DeckMasterFormat, [Deck.MasterBackground, Deck.MasterShapes,
                                                                                  Deck.MasterColorMap, Deck.MasterTextStyles])),
    TTestPart.Create('ppt/slideMasters/_rels/slideMaster1.xml.rels', DeckMasterRelsXml),
    TTestPart.Create('ppt/theme/theme1.xml', DeckThemeXml),
    TTestPart.Create('ppt/tableStyles.xml', Format(DeckTableStylesFormat, [Deck.TableStyles]))
  ]);
end;

class procedure TTestPackage.WriteDocx(const FileName, BodyXml: string);
begin
  var Zip := TZipFile.Create;
  try
    Zip.Open(FileName, zmWrite);
    Zip.Add(TEncoding.UTF8.GetBytes(DocxContentTypesXml), '[Content_Types].xml');
    Zip.Add(TEncoding.UTF8.GetBytes(DocxRootRelsXml), '_rels/.rels');
    Zip.Add(TEncoding.UTF8.GetBytes(DocumentPrefix + BodyXml + DocumentSuffix), 'word/document.xml');
    Zip.Close;
  finally
    Zip.Free;
  end;
end;

class procedure TTestPackage.WritePptx(const FileName, SlideXml: string);
begin
  var Zip := TZipFile.Create;
  try
    Zip.Open(FileName, zmWrite);
    Zip.Add(TEncoding.UTF8.GetBytes(PptxContentTypesXml), '[Content_Types].xml');
    Zip.Add(TEncoding.UTF8.GetBytes(PptxRootRelsXml), '_rels/.rels');
    Zip.Add(TEncoding.UTF8.GetBytes(PresentationXml), 'ppt/presentation.xml');
    Zip.Add(TEncoding.UTF8.GetBytes(PresentationRelsXml), 'ppt/_rels/presentation.xml.rels');
    Zip.Add(TEncoding.UTF8.GetBytes(SlidePrefix + SlideXml + SlideSuffix), 'ppt/slides/slide1.xml');
    Zip.Close;
  finally
    Zip.Free;
  end;
end;

class procedure TTestPackage.WritePptxWithNotes(const FileName, SlideXml, NotesShapesXml: string);
begin
  WriteParts(FileName, [
    TTestPart.Create('[Content_Types].xml', PptxContentTypesXml),
    TTestPart.Create('_rels/.rels', PptxRootRelsXml),
    TTestPart.Create('ppt/presentation.xml', PresentationXml),
    TTestPart.Create('ppt/_rels/presentation.xml.rels', PresentationRelsXml),
    TTestPart.Create('ppt/slides/slide1.xml', SlidePrefix + SlideXml + SlideSuffix),
    TTestPart.Create('ppt/slides/_rels/slide1.xml.rels', SlideRelsXml),
    TTestPart.Create('ppt/notesSlides/notesSlide1.xml', NotesPrefix + NotesShapesXml + NotesSuffix)
  ]);
end;

class procedure TTestPackage.WriteXlsx(const FileName, SheetDataXml: string);
begin
  var Zip := TZipFile.Create;
  try
    Zip.Open(FileName, zmWrite);
    Zip.Add(TEncoding.UTF8.GetBytes(XlsxContentTypesXml), '[Content_Types].xml');
    Zip.Add(TEncoding.UTF8.GetBytes(XlsxRootRelsXml), '_rels/.rels');
    Zip.Add(TEncoding.UTF8.GetBytes(WorkbookXml), 'xl/workbook.xml');
    Zip.Add(TEncoding.UTF8.GetBytes(WorkbookRelsXml), 'xl/_rels/workbook.xml.rels');
    Zip.Add(TEncoding.UTF8.GetBytes(SheetPrefix + SheetDataXml + SheetSuffix), 'xl/worksheets/sheet1.xml');
    Zip.Close;
  finally
    Zip.Free;
  end;
end;

end.
