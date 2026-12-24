unit Office4D.Metadata;

interface

uses
  System.SysUtils,
  System.DateUtils,
  Office4D.Package,
  Office4D.Types,
  Office4D.Xml;

type
  TDocumentMetadata = record
    Title: string;
    Subject: string;
    Creator: string;
    Keywords: string;
    Description: string;
    LastModifiedBy: string;
    Revision: string;
    Created: TDateTime;
    Modified: TDateTime;
    Category: string;

    procedure Clear;
  end;

  TMetadataParser = class
  private
    function GetElementValue(const Xml, NamespaceUri, ConventionalPrefix, LocalName: string): string;
    function TryFindProperty(const Xml, NamespaceUri, ConventionalPrefix, LocalName: string; out Element: TXmlElement): Boolean;
    function ParseW3CDateTime(const DateStr: string): TDateTime;
  public
    function Parse(const XmlContent: string): TDocumentMetadata;

    /// <summary>
    /// Reads the core properties of an opened package. A package that carries
    /// no docProps/core.xml yields cleared metadata rather than an error: the
    /// part is optional, and every format in this library treats it that way.
    /// </summary>
    class function ParsePackage(const Package: TOXMLPackage): TDocumentMetadata; static;
  end;

implementation

const
  PrefixDublinCore     = 'dc:';
  PrefixCoreProperties = 'cp:';
  PrefixDcTerms        = 'dcterms:';
  ElementStart         = '<';

{ TMetadataParser }

class function TMetadataParser.ParsePackage(const Package: TOXMLPackage): TDocumentMetadata;
begin
  Result.Clear;

  if not Package.PartExists(PartCoreProperties) then
    Exit;

  var Parser := TMetadataParser.Create;
  try
    Result := Parser.Parse(Package.GetPartContent(PartCoreProperties));
  finally
    Parser.Free;
  end;
end;

{ TDocumentMetadata }

procedure TDocumentMetadata.Clear;
begin
  Title := '';
  Subject := '';
  Creator := '';
  Keywords := '';
  Description := '';
  LastModifiedBy := '';
  Revision := '';
  Created := 0;
  Modified := 0;
  Category := '';
end;

{ TMetadataParser }

function TMetadataParser.GetElementValue(const Xml, NamespaceUri, ConventionalPrefix, LocalName: string): string;
begin
  var Element: TXmlElement;
  if not TryFindProperty(Xml, NamespaceUri, ConventionalPrefix, LocalName, Element) then
    Exit('');

  const Value = Element.Inner;
  const HoldsChildElements = Value.Contains(ElementStart);
  if HoldsChildElements then
    Exit('');

  const DecodedValue = TXml.Unescape(Value);
  Result := DecodedValue.Trim;
end;

// A property is looked up under the prefix the part binds to its namespace. A
// part that leaves the namespace undeclared is read by the prefix writers use.
function TMetadataParser.TryFindProperty(const Xml, NamespaceUri, ConventionalPrefix, LocalName: string;
                                         out Element: TXmlElement): Boolean;
begin
  const DeclaredPrefix = TXml.PrefixOf(Xml, NamespaceUri);
  Result := TXml.TryFindElement(Xml, DeclaredPrefix + LocalName, Element);
  if Result then
    Exit;

  const IsOtherPrefix = (DeclaredPrefix <> ConventionalPrefix);
  Result := (IsOtherPrefix and TXml.TryFindElement(Xml, ConventionalPrefix + LocalName, Element));
end;

function TMetadataParser.ParseW3CDateTime(const DateStr: string): TDateTime;
begin
  Result := 0;
  if DateStr = '' then
    Exit;

  Result := ISO8601ToDate(DateStr, False);
end;

function TMetadataParser.Parse(const XmlContent: string): TDocumentMetadata;
begin
  Result.Clear;

  Result.Title       := GetElementValue(XmlContent, NsDublinCore, PrefixDublinCore, 'title');
  Result.Subject     := GetElementValue(XmlContent, NsDublinCore, PrefixDublinCore, 'subject');
  Result.Creator     := GetElementValue(XmlContent, NsDublinCore, PrefixDublinCore, 'creator');
  Result.Description := GetElementValue(XmlContent, NsDublinCore, PrefixDublinCore, 'description');

  Result.Keywords       := GetElementValue(XmlContent, NsCoreProperties, PrefixCoreProperties, 'keywords');
  Result.LastModifiedBy := GetElementValue(XmlContent, NsCoreProperties, PrefixCoreProperties, 'lastModifiedBy');
  Result.Revision       := GetElementValue(XmlContent, NsCoreProperties, PrefixCoreProperties, 'revision');
  Result.Category       := GetElementValue(XmlContent, NsCoreProperties, PrefixCoreProperties, 'category');

  Result.Created  := ParseW3CDateTime(GetElementValue(XmlContent, NsDcTerms, PrefixDcTerms, 'created'));
  Result.Modified := ParseW3CDateTime(GetElementValue(XmlContent, NsDcTerms, PrefixDcTerms, 'modified'));
end;

end.
