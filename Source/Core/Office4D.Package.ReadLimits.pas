unit Office4D.Package.ReadLimits;

interface

type
  TPackageReadLimits = record
  public
    const
      DefaultMaxNestingDepth = 64;

  public
    MaxPartSize: Int64;
    MaxPackageSize: Int64;

    /// <summary>
    /// How many levels deep a paragraph may sit inside other paragraphs, or an
    /// mc:AlternateContent inside others. Unlike the size limits this one cannot
    /// be switched off: 0 selects DefaultMaxNestingDepth.
    /// </summary>
    MaxNestingDepth: Integer;

    class function Create(const MaxPartSize, MaxPackageSize: Int64): TPackageReadLimits; overload; static;
    class function Create(const MaxPartSize, MaxPackageSize: Int64; const MaxNestingDepth: Integer): TPackageReadLimits; overload; static;
    class function Unlimited: TPackageReadLimits; static;

    function IsUnlimited: Boolean;
    function IsPartSizeAllowed(const PartSize: Int64): Boolean;
    function IsPackageSizeAllowed(const PackageSize: Int64): Boolean;

    function GetNestingDepthLimit: Integer;
  end;

implementation

const
  NoLimit = 0;

class function TPackageReadLimits.Create(const MaxPartSize, MaxPackageSize: Int64): TPackageReadLimits;
begin
  Result := Create(MaxPartSize, MaxPackageSize, DefaultMaxNestingDepth);
end;

class function TPackageReadLimits.Create(const MaxPartSize, MaxPackageSize: Int64; const MaxNestingDepth: Integer): TPackageReadLimits;
begin
  Result.MaxPartSize     := MaxPartSize;
  Result.MaxPackageSize  := MaxPackageSize;
  Result.MaxNestingDepth := MaxNestingDepth;
end;

class function TPackageReadLimits.Unlimited: TPackageReadLimits;
begin
  Result := Create(NoLimit, NoLimit);
end;

function TPackageReadLimits.IsUnlimited: Boolean;
begin
  const HasPartLimit    = (MaxPartSize > NoLimit);
  const HasPackageLimit = (MaxPackageSize > NoLimit);
  Result := not (HasPartLimit or HasPackageLimit);
end;

function TPackageReadLimits.IsPartSizeAllowed(const PartSize: Int64): Boolean;
begin
  const HasPartLimit = (MaxPartSize > NoLimit);
  Result := (not HasPartLimit) or (PartSize <= MaxPartSize);
end;

function TPackageReadLimits.IsPackageSizeAllowed(const PackageSize: Int64): Boolean;
begin
  const HasPackageLimit = (MaxPackageSize > NoLimit);
  Result := (not HasPackageLimit) or (PackageSize <= MaxPackageSize);
end;

function TPackageReadLimits.GetNestingDepthLimit: Integer;
begin
  const HasOwnDepth = (MaxNestingDepth > 0);
  if HasOwnDepth then
    Result := MaxNestingDepth
  else
    Result := DefaultMaxNestingDepth;
end;

end.
