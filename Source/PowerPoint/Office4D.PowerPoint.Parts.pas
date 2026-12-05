unit Office4D.PowerPoint.Parts;

interface

uses
  Office4D.PowerPoint,
  Office4D.Package,
  Office4D.Relationships;

type
  /// <summary>
  /// One XML part of a presentation (a slide, a layout, a master, a theme)
  /// with its relationships, so pictures and related parts can be found from
  /// the part that refers to them. The XML has its mc:AlternateContent
  /// already reduced to the branch a consumer reads.
  /// </summary>
  TPowerPointPart = class
  private
    FPackage: TOXMLPackage;
    FPath: string;
    FXml: string;
    FRelationships: TRelationships;
  public
    constructor Create(const Package: TOXMLPackage; const Path: string);
    destructor Destroy; override;

    function TryGetRelatedPath(const RelationshipId: string; out PartPath: string): Boolean;
    function TryGetRelatedPathOfType(const RelTypeSuffix: string; out PartPath: string): Boolean;

    /// <summary>
    /// The bytes and extension of the picture part RelationshipId points at.
    /// </summary>
    function TryReadPicture(const RelationshipId: string; out Picture: TPowerPointPicture): Boolean;

    property Package: TOXMLPackage read FPackage;
    property Path: string read FPath;
    property Xml: string read FXml;
  end;

implementation

uses
  System.SysUtils,
  System.IOUtils,
  Office4D.Xml;

{ TPowerPointPart }

constructor TPowerPointPart.Create(const Package: TOXMLPackage; const Path: string);
begin
  inherited Create;
  FPackage := Package;
  FPath := Path;
  FRelationships := TRelationships.Create;

  if FPackage.PartExists(Path) then
    FXml := TXml.ReduceAlternateContent(FPackage.GetPartContent(Path));

  const RelationshipsPath = TRelationships.RelationshipsPartOf(Path);
  if FPackage.PartExists(RelationshipsPath) then
    FRelationships.LoadFromXml(FPackage.GetPartContent(RelationshipsPath));
end;

destructor TPowerPointPart.Destroy;
begin
  FRelationships.Free;
  inherited;
end;

function TPowerPointPart.TryGetRelatedPath(const RelationshipId: string; out PartPath: string): Boolean;
begin
  var Relationship: TRelationship;
  const IsKnown = ((not RelationshipId.IsEmpty) and FRelationships.TryGetById(RelationshipId, Relationship));
  if not IsKnown then
    Exit(False);

  PartPath := TRelationships.ResolveTarget(FPath, Relationship.Target);
  Result := FPackage.PartExists(PartPath);
end;

function TPowerPointPart.TryGetRelatedPathOfType(const RelTypeSuffix: string; out PartPath: string): Boolean;
begin
  for var Relationship in FRelationships.Relationships do
  begin
    if Relationship.RelType.EndsWith(RelTypeSuffix) then
    begin
      PartPath := TRelationships.ResolveTarget(FPath, Relationship.Target);
      Exit(FPackage.PartExists(PartPath));
    end;
  end;

  Result := False;
end;

function TPowerPointPart.TryReadPicture(const RelationshipId: string; out Picture: TPowerPointPicture): Boolean;
begin
  var PicturePath: string;
  if not TryGetRelatedPath(RelationshipId, PicturePath) then
    Exit(False);

  const FileExtension = TPath.GetExtension(PicturePath);
  const Extension = FileExtension.TrimLeft(['.']).ToLower;
  Picture := TPowerPointPicture.Create(FPackage.GetPartBytes(PicturePath), Extension);
  Result := True;
end;

end.
