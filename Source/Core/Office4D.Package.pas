unit Office4D.Package;

interface

uses
  System.Classes,
  System.SysUtils,
  System.Zip,
  System.Generics.Collections,
  Office4D.Package.ReadLimits;

type
  TOXMLPackage = class
  private
    FFileName: string;
    FIsOpen: Boolean;
    FZipFile: TZipFile;
    FOwnsStream: Boolean;
    FStream: TStream;
    FReadLimits: TPackageReadLimits;
    FBytesRead: Int64;

    // Entry index by part name as GetPartKey spells it. Of entries with the
    // same name the first one wins.
    FPartIndexes: TDictionary<string, Integer>;

    function NormalizePath(const PartName: string): string;
    function GetPartKey(const PartName: string): string;
    procedure IndexParts;
    procedure GuardOpen;
    function TryGetPartIndex(const PartName: string; out PartIndex: Integer): Boolean;
    function ReadPart(const PartIndex: Integer): TBytes;
    function ReadPartWithinLimits(const PartIndex: Integer): TBytes;
    procedure CheckDeclaredSize(const PartIndex: Integer; const PartName: string);
    function CopyWithinLimits(const Source: TStream; const PartName: string): TBytes;
    procedure CheckPartSize(const PartName: string; const PartSize: Int64);
  public
    constructor Create;
    destructor Destroy; override;

    procedure Open(const FileName: string); overload;
    procedure Open(const Stream: TStream); overload;
    procedure Close;
    function PartExists(const PartName: string): Boolean;
    function GetPartBytes(const PartName: string): TBytes;
    function GetPartStream(const PartName: string): TStream;
    function GetPartContent(const PartName: string): string;

    /// <summary>
    /// Counts text a reader derives from the package instead of reading it,
    /// such as the formula of every cell of a shared formula, toward
    /// MaxPackageSize, as if the package had spelled it out.
    /// </summary>
    procedure CountDerivedContent(const ContentSize: Int64);

    property FileName: string read FFileName;
    property IsOpen: Boolean read FIsOpen;
    property ReadLimits: TPackageReadLimits read FReadLimits write FReadLimits;
  end;

implementation

uses
  Office4D.Errors;

const
  ReadBufferSize         = 64 * 1024;
  Zip64SizeMarker        = $FFFFFFFF;
  PackageNotOpenMessage  = 'Package is not open';
  PartNotFoundMessage    = 'Part not found in package: %s';
  PartTooLargeMessage    = 'Part %s exceeds the maximum part size of %d bytes';
  PackageTooLargeMessage = 'Reading part %s exceeds the maximum package size of %d bytes';
  DerivedTooLargeMessage = 'Content derived from the package exceeds the maximum package size of %d bytes';

{ TOXMLPackage }

constructor TOXMLPackage.Create;
begin
  inherited Create;
  FIsOpen := False;
  FZipFile := nil;
  FStream := nil;
  FOwnsStream := False;
  FReadLimits := TPackageReadLimits.Default;
  FPartIndexes := TDictionary<string, Integer>.Create;
end;

destructor TOXMLPackage.Destroy;
begin
  Close;
  FPartIndexes.Free;
  inherited;
end;

function TOXMLPackage.NormalizePath(const PartName: string): string;
begin
  Result := StringReplace(PartName, '\', '/', [rfReplaceAll]);
end;

function TOXMLPackage.GetPartKey(const PartName: string): string;
begin
  const NormalizedName = NormalizePath(PartName);
  Result := LowerCase(NormalizedName);
end;

procedure TOXMLPackage.IndexParts;
begin
  FPartIndexes.Clear;

  const EntryNames = FZipFile.FileNames;
  for var Index := 0 to High(EntryNames) do
  begin
    const PartKey = GetPartKey(EntryNames[Index]);
    if not FPartIndexes.ContainsKey(PartKey) then
      FPartIndexes.Add(PartKey, Index);
  end;
end;

procedure TOXMLPackage.Open(const FileName: string);
begin
  Close;

  if not FileExists(FileName) then
    raise EPackageNotFound.CreateFmt('Package file not found: %s', [FileName]);

  FZipFile := TZipFile.Create;
  try
    FZipFile.Open(FileName, zmRead);
  except
    on E: Exception do
    begin
      FreeAndNil(FZipFile);
      raise EPackageInvalid.CreateFmt('Invalid package file: %s (%s)', [FileName, E.Message]);
    end;
  end;

  IndexParts;
  FFileName := FileName;
  FIsOpen := True;
end;

procedure TOXMLPackage.Open(const Stream: TStream);
begin
  Close;

  FZipFile := TZipFile.Create;
  try
    FZipFile.Open(Stream, zmRead);
  except
    on E: Exception do
    begin
      FreeAndNil(FZipFile);
      raise EPackageInvalid.CreateFmt('Invalid package stream: %s', [E.Message]);
    end;
  end;

  IndexParts;
  FFileName := '';
  FStream := Stream;
  FOwnsStream := False;
  FIsOpen := True;
end;

procedure TOXMLPackage.Close;
begin
  if FZipFile <> nil then
  begin
    if FZipFile.Mode <> zmClosed then
      FZipFile.Close;
    FreeAndNil(FZipFile);
  end;
  FPartIndexes.Clear;
  FFileName := '';
  FStream := nil;
  FOwnsStream := False;
  FIsOpen := False;
  FBytesRead := 0;
end;

function TOXMLPackage.PartExists(const PartName: string): Boolean;
begin
  if not FIsOpen then
    Exit(False);

  var PartIndex: Integer;
  Result := TryGetPartIndex(PartName, PartIndex);
end;

function TOXMLPackage.GetPartBytes(const PartName: string): TBytes;
begin
  GuardOpen;

  var PartIndex: Integer;
  if not TryGetPartIndex(PartName, PartIndex) then
    raise EPartNotFound.CreateFmt(PartNotFoundMessage, [PartName]);

  Result := ReadPart(PartIndex);
end;

function TOXMLPackage.GetPartStream(const PartName: string): TStream;
begin
  const PartBytes = GetPartBytes(PartName);
  Result := TBytesStream.Create(PartBytes);
end;

procedure TOXMLPackage.GuardOpen;
begin
  if not FIsOpen then
    raise EPackageException.Create(PackageNotOpenMessage);
end;

function TOXMLPackage.TryGetPartIndex(const PartName: string; out PartIndex: Integer): Boolean;
begin
  const PartKey = GetPartKey(PartName);
  Result := FPartIndexes.TryGetValue(PartKey, PartIndex);
end;

function TOXMLPackage.ReadPart(const PartIndex: Integer): TBytes;
begin
  if FReadLimits.IsUnlimited then
  begin
    FZipFile.Read(PartIndex, Result);
    Exit;
  end;

  Result := ReadPartWithinLimits(PartIndex);
  FBytesRead := FBytesRead + Length(Result);
end;

function TOXMLPackage.ReadPartWithinLimits(const PartIndex: Integer): TBytes;
begin
  const PartName = FZipFile.FileName[PartIndex];
  CheckDeclaredSize(PartIndex, PartName);

  var Decompressed: TStream;
  var LocalHeader: TZipHeader;
  FZipFile.Read(PartIndex, Decompressed, LocalHeader);
  try
    Result := CopyWithinLimits(Decompressed, PartName);
  finally
    Decompressed.Free;
  end;
end;

procedure TOXMLPackage.CheckDeclaredSize(const PartIndex: Integer; const PartName: string);
begin
  const CentralHeader = FZipFile.FileInfo[PartIndex];

  // A zip64 entry keeps its size in an extra field and states this marker
  // here. Its size is checked while it is unpacked, like every other part.
  const IsSizeStatedElsewhere = (CentralHeader.UncompressedSize = Zip64SizeMarker);
  if IsSizeStatedElsewhere then
    Exit;

  const DeclaredSize: Int64 = CentralHeader.UncompressedSize;
  CheckPartSize(PartName, DeclaredSize);
end;

function TOXMLPackage.CopyWithinLimits(const Source: TStream; const PartName: string): TBytes;
begin
  var Buffer: TBytes;
  SetLength(Buffer, ReadBufferSize);

  const Output = TBytesStream.Create;
  try
    var ChunkSize := Source.Read(Buffer[0], ReadBufferSize);
    var HasChunk  := (ChunkSize > 0);
    while HasChunk do
    begin
      const PartSize = Output.Size + ChunkSize;
      CheckPartSize(PartName, PartSize);

      Output.WriteBuffer(Buffer[0], ChunkSize);
      ChunkSize := Source.Read(Buffer[0], ReadBufferSize);
      HasChunk  := (ChunkSize > 0);
    end;

    Result := Output.Bytes;
    SetLength(Result, Output.Size);
  finally
    Output.Free;
  end;
end;

procedure TOXMLPackage.CheckPartSize(const PartName: string; const PartSize: Int64);
begin
  const IsPartAllowed = FReadLimits.IsPartSizeAllowed(PartSize);
  if not IsPartAllowed then
    raise EPartTooLarge.CreateFmt(PartTooLargeMessage, [PartName, FReadLimits.MaxPartSize]);

  const PackageSize      = FBytesRead + PartSize;
  const IsPackageAllowed = FReadLimits.IsPackageSizeAllowed(PackageSize);
  if not IsPackageAllowed then
    raise EPackageTooLarge.CreateFmt(PackageTooLargeMessage, [PartName, FReadLimits.MaxPackageSize]);
end;

procedure TOXMLPackage.CountDerivedContent(const ContentSize: Int64);
begin
  if FReadLimits.IsUnlimited then
    Exit;

  const PackageSize      = FBytesRead + ContentSize;
  const IsPackageAllowed = FReadLimits.IsPackageSizeAllowed(PackageSize);
  if not IsPackageAllowed then
    raise EPackageTooLarge.CreateFmt(DerivedTooLargeMessage, [FReadLimits.MaxPackageSize]);

  FBytesRead := PackageSize;
end;

function TOXMLPackage.GetPartContent(const PartName: string): string;
begin
  var Stream := GetPartStream(PartName);
  try
    var Reader := TStreamReader.Create(Stream, TEncoding.UTF8);
    try
      Result := Reader.ReadToEnd;
    finally
      Reader.Free;
    end;
  finally
    Stream.Free;
  end;
end;

end.
