unit Office4D.Package.ReadLimits;

interface

type
  /// <summary>
  /// What a reader accepts from one package. A new document, workbook or
  /// presentation reads with Default; Unlimited lifts the size limits.
  /// </summary>
  TPackageReadLimits = record
  public
    const
      /// 512 MB uncompressed for one part.
      DefaultMaxPartSize: Int64 = 512 * 1024 * 1024;

      /// 2 GB uncompressed for all parts read during one load together.
      DefaultMaxPackageSize: Int64 = Int64(2) * 1024 * 1024 * 1024;

      DefaultMaxNestingDepth = 64;
      DefaultMaxSheetCount   = 10000;

  public
    /// Uncompressed bytes of one part; 0 means no limit.
    MaxPartSize: Int64;

    /// Uncompressed bytes of all parts read during one load, plus the text a
    /// reader derives from them; 0 means no limit.
    MaxPackageSize: Int64;

    /// <summary>
    /// How many levels deep a paragraph may sit inside other paragraphs, or an
    /// mc:AlternateContent inside others. 0 selects DefaultMaxNestingDepth, so
    /// there is always a depth limit. Readers descend one call per level: a
    /// depth far above the default trades that protection for stack space.
    /// </summary>
    MaxNestingDepth: Integer;

    /// <summary>
    /// How many sheets a workbook may hold. 0 selects DefaultMaxSheetCount, so
    /// there is always a sheet limit; set a higher number to read more sheets.
    /// </summary>
    MaxSheetCount: Integer;

    class function Create(const MaxPartSize, MaxPackageSize: Int64): TPackageReadLimits; overload; static;
    class function Create(const MaxPartSize, MaxPackageSize: Int64; const MaxNestingDepth: Integer): TPackageReadLimits; overload; static;

    /// The limits a reader starts with: DefaultMaxPartSize, DefaultMaxPackageSize,
    /// DefaultMaxNestingDepth and DefaultMaxSheetCount.
    class function Default: TPackageReadLimits; static;

    /// No limit on sizes, for documents from a trusted source that are larger
    /// than Default allows. The nesting depth and the sheet count keep their
    /// defaults.
    class function Unlimited: TPackageReadLimits; static;

    function IsUnlimited: Boolean;
    function IsPartSizeAllowed(const PartSize: Int64): Boolean;
    function IsPackageSizeAllowed(const PackageSize: Int64): Boolean;

    function GetNestingDepthLimit: Integer;
    function GetSheetCountLimit: Integer;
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
  Result.MaxSheetCount   := DefaultMaxSheetCount;
end;

class function TPackageReadLimits.Default: TPackageReadLimits;
begin
  Result := Create(DefaultMaxPartSize, DefaultMaxPackageSize);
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

function TPackageReadLimits.GetSheetCountLimit: Integer;
begin
  const HasOwnCount = (MaxSheetCount > 0);
  if HasOwnCount then
    Result := MaxSheetCount
  else
    Result := DefaultMaxSheetCount;
end;

end.
