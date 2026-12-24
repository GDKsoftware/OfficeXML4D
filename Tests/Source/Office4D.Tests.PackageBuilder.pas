unit Office4D.Tests.PackageBuilder;

interface

uses
  System.SysUtils,
  System.Classes;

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
  /// Writes the smallest package a reader accepts around a piece of body XML,
  /// so a test can state the construct it is about and nothing else. What the
  /// test cares about is the XML it passes in; everything else here is the
  /// wrapping an OPC package needs to be openable at all.
  /// </summary>
  TTestPackage = record
  private
    class function IsHeaderOf(const ZipBytes, NameBytes: TBytes; const Offset: Integer; const Signature: Cardinal;
                              const NameLengthOffset, NameOffset: Integer): Boolean; static;
    class function ReadUInt16(const ZipBytes: TBytes; const Offset: Integer): Cardinal; static;
    class function ReadUInt32(const ZipBytes: TBytes; const Offset: Integer): Cardinal; static;
    class procedure WriteUInt32(const ZipBytes: TBytes; const Offset: Integer; const Value: Cardinal); static;
    class procedure WriteZip64EntryFields(const Writer: TBinaryWriter; const Checksum: Cardinal; const NameLength: Integer); static;
    class procedure WriteZip64Sizes(const Writer: TBinaryWriter; const ContentSize: Integer); static;

  public
    /// Writes a .docx whose w:body holds BodyXml.
    class procedure WriteDocx(const FileName, BodyXml: string); static;

    class procedure WriteDocxWithParts(const FileName, BodyXml: string; const ExtraParts: TArray<TTestPart>); static;

    class procedure OverwriteDeclaredSize(const FileName, PartName: string; const DeclaredSize: Cardinal); static;

    /// Writes a single slide .pptx whose p:spTree holds SlideXml.
    class procedure WritePptx(const FileName, SlideXml: string); static;

    /// Writes a single sheet .xlsx whose sheetData holds SheetDataXml.
    class procedure WriteXlsx(const FileName, SheetDataXml: string); static;

    /// Writes a package holding exactly Parts, so a test controls every part,
    /// including how a particular writing tool shapes its XML.
    class procedure WriteParts(const FileName: string; const Parts: TArray<TTestPart>); static;

    /// Writes a package of one stored part whose sizes stand in zip64 extra
    /// fields, the way a tool that always writes zip64 stores even a small part.
    class procedure WriteZip64Part(const FileName: string; const Part: TTestPart); static;
  end;

implementation

uses
  System.IOUtils,
  System.ZLib,
  System.Zip;

const
  RelationshipsNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
  ContentTypesNs = 'http://schemas.openxmlformats.org/package/2006/content-types';
  RelTypeOfficeDocument = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
  RelTypeSlide = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
  RelTypeWorksheet = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';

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

  LocalHeaderSignature          = $04034B50;
  LocalHeaderSizeOffset         = 22;
  LocalHeaderNameLengthOffset   = 26;
  LocalHeaderNameOffset         = 30;
  CentralHeaderSignature        = $02014B50;
  CentralHeaderSizeOffset       = 24;
  CentralHeaderNameLengthOffset = 28;
  CentralHeaderNameOffset       = 46;
  BitsPerByte                   = 8;
  BytesPerWord                  = 2;
  BitsPerWord                   = BytesPerWord * BitsPerByte;
  BytesPerUInt32                = 4;
  ByteMask                      = $FF;

  EndOfCentralDirectorySignature = $06054B50;
  Zip64VersionNeeded             = 45;
  Utf8NameFlag                   = $0800;
  StoredMethod                   = 0;
  NoTimestamp                    = 0;
  SizeInExtraField               = $FFFFFFFF;
  Zip64ExtraFieldId              = $0001;
  Zip64SizesLength               = 16;
  Zip64ExtraFieldLength          = 4 + Zip64SizesLength;
  NoValue                        = 0;
  OneEntry                       = 1;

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

class procedure TTestPackage.WriteZip64Part(const FileName: string; const Part: TTestPart);
begin
  const NameBytes     = TEncoding.UTF8.GetBytes(Part.Name);
  const Content       = TEncoding.UTF8.GetBytes(Part.Content);
  const EmptyChecksum = crc32(0, nil, 0);
  const Checksum      = crc32(EmptyChecksum, @Content[0], Length(Content));

  const Output = TFileStream.Create(FileName, fmCreate);
  const Writer = TBinaryWriter.Create(Output);
  try
    Writer.Write(Cardinal(LocalHeaderSignature));
    WriteZip64EntryFields(Writer, Checksum, Length(NameBytes));
    Writer.Write(NameBytes);
    WriteZip64Sizes(Writer, Length(Content));
    Writer.Write(Content);

    const DirectoryStart = Cardinal(Output.Position);
    Writer.Write(Cardinal(CentralHeaderSignature));
    Writer.Write(Word(Zip64VersionNeeded));
    WriteZip64EntryFields(Writer, Checksum, Length(NameBytes));
    // Comment length, disk number and internal attributes; then the external
    // attributes and the offset of the local header.
    Writer.Write(Word(NoValue));
    Writer.Write(Word(NoValue));
    Writer.Write(Word(NoValue));
    Writer.Write(Cardinal(NoValue));
    Writer.Write(Cardinal(NoValue));
    Writer.Write(NameBytes);
    WriteZip64Sizes(Writer, Length(Content));
    const DirectorySize = Cardinal(Output.Position) - DirectoryStart;

    Writer.Write(Cardinal(EndOfCentralDirectorySignature));
    Writer.Write(Word(NoValue));
    Writer.Write(Word(NoValue));
    Writer.Write(Word(OneEntry));
    Writer.Write(Word(OneEntry));
    Writer.Write(DirectorySize);
    Writer.Write(DirectoryStart);
    Writer.Write(Word(NoValue));
  finally
    Writer.Free;
    Output.Free;
  end;
end;

// The fields a local header and a central header share, from the version
// needed up to the length of the extra field.
class procedure TTestPackage.WriteZip64EntryFields(const Writer: TBinaryWriter; const Checksum: Cardinal;
                                                   const NameLength: Integer);
begin
  Writer.Write(Word(Zip64VersionNeeded));
  Writer.Write(Word(Utf8NameFlag));
  Writer.Write(Word(StoredMethod));
  Writer.Write(Word(NoTimestamp));
  Writer.Write(Word(NoTimestamp));
  Writer.Write(Checksum);
  Writer.Write(Cardinal(SizeInExtraField));
  Writer.Write(Cardinal(SizeInExtraField));
  Writer.Write(Word(NameLength));
  Writer.Write(Word(Zip64ExtraFieldLength));
end;

// A stored part: the uncompressed and the compressed size are the same.
class procedure TTestPackage.WriteZip64Sizes(const Writer: TBinaryWriter; const ContentSize: Integer);
begin
  Writer.Write(Word(Zip64ExtraFieldId));
  Writer.Write(Word(Zip64SizesLength));
  Writer.Write(UInt64(ContentSize));
  Writer.Write(UInt64(ContentSize));
end;

class procedure TTestPackage.WriteDocx(const FileName, BodyXml: string);
begin
  WriteDocxWithParts(FileName, BodyXml, []);
end;

class procedure TTestPackage.WriteDocxWithParts(const FileName, BodyXml: string; const ExtraParts: TArray<TTestPart>);
begin
  const DocumentXml   = DocumentPrefix + BodyXml + DocumentSuffix;
  const StandardParts: TArray<TTestPart> = [TTestPart.Create('[Content_Types].xml', DocxContentTypesXml),
                                            TTestPart.Create('_rels/.rels', DocxRootRelsXml),
                                            TTestPart.Create('word/document.xml', DocumentXml)];
  const AllParts: TArray<TTestPart> = StandardParts + ExtraParts;
  WriteParts(FileName, AllParts);
end;

class procedure TTestPackage.OverwriteDeclaredSize(const FileName, PartName: string; const DeclaredSize: Cardinal);
begin
  const ZipBytes  = TFile.ReadAllBytes(FileName);
  const NameBytes = TEncoding.UTF8.GetBytes(PartName);

  for var Offset := 0 to Length(ZipBytes) - CentralHeaderNameOffset do
  begin
    const IsLocalHeader = IsHeaderOf(ZipBytes, NameBytes, Offset, LocalHeaderSignature,
                                     LocalHeaderNameLengthOffset, LocalHeaderNameOffset);
    const IsCentralHeader = IsHeaderOf(ZipBytes, NameBytes, Offset, CentralHeaderSignature,
                                       CentralHeaderNameLengthOffset, CentralHeaderNameOffset);
    if IsLocalHeader then
      WriteUInt32(ZipBytes, Offset + LocalHeaderSizeOffset, DeclaredSize);
    if IsCentralHeader then
      WriteUInt32(ZipBytes, Offset + CentralHeaderSizeOffset, DeclaredSize);
  end;

  TFile.WriteAllBytes(FileName, ZipBytes);
end;

class function TTestPackage.IsHeaderOf(const ZipBytes, NameBytes: TBytes; const Offset: Integer; const Signature: Cardinal;
                                       const NameLengthOffset, NameOffset: Integer): Boolean;
begin
  const FoundSignature = ReadUInt32(ZipBytes, Offset);
  const IsSignature    = (FoundSignature = Signature);
  if not IsSignature then
    Exit(False);

  const NameLength      = ReadUInt16(ZipBytes, Offset + NameLengthOffset);
  const NameStart       = Offset + NameOffset;
  const NameFits        = (NameStart + Integer(NameLength) <= Length(ZipBytes));
  const HasSameSize     = (Integer(NameLength) = Length(NameBytes));
  const CanHoldSameName = (NameFits and HasSameSize);
  if not CanHoldSameName then
    Exit(False);

  const FoundNameBytes = Copy(ZipBytes, NameStart, NameLength);
  const ExpectedName   = TEncoding.UTF8.GetString(NameBytes);
  const FoundName      = TEncoding.UTF8.GetString(FoundNameBytes);
  Result := (FoundName = ExpectedName);
end;

class function TTestPackage.ReadUInt16(const ZipBytes: TBytes; const Offset: Integer): Cardinal;
begin
  Result := ZipBytes[Offset] or (ZipBytes[Offset + 1] shl BitsPerByte);
end;

class function TTestPackage.ReadUInt32(const ZipBytes: TBytes; const Offset: Integer): Cardinal;
begin
  const LowWord  = ReadUInt16(ZipBytes, Offset);
  const HighWord = ReadUInt16(ZipBytes, Offset + BytesPerWord);
  Result := LowWord or (HighWord shl BitsPerWord);
end;

class procedure TTestPackage.WriteUInt32(const ZipBytes: TBytes; const Offset: Integer; const Value: Cardinal);
begin
  for var ByteIndex := 0 to BytesPerUInt32 - 1 do
  begin
    const Shift = ByteIndex * BitsPerByte;
    ZipBytes[Offset + ByteIndex] := (Value shr Shift) and ByteMask;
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
