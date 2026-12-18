unit Office4D.Package.ReadLimits;

interface

type
  TPackageReadLimits = record
  public
    MaxPartSize: Int64;
    MaxPackageSize: Int64;

    class function Create(const MaxPartSize, MaxPackageSize: Int64): TPackageReadLimits; static;
    class function Unlimited: TPackageReadLimits; static;

    function IsUnlimited: Boolean;
    function IsPartSizeAllowed(const PartSize: Int64): Boolean;
    function IsPackageSizeAllowed(const PackageSize: Int64): Boolean;
  end;

implementation

const
  NoLimit = 0;

class function TPackageReadLimits.Create(const MaxPartSize, MaxPackageSize: Int64): TPackageReadLimits;
begin
  Result.MaxPartSize    := MaxPartSize;
  Result.MaxPackageSize := MaxPackageSize;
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

end.
