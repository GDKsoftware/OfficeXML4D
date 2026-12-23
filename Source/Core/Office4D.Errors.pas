unit Office4D.Errors;

interface

uses
  System.SysUtils;

type
  EOfficeDocumentException = class(Exception);

  EPackageException = class(EOfficeDocumentException);
  EPackageNotFound = class(EPackageException);
  EPackageInvalid = class(EPackageException);
  EPartNotFound = class(EPackageException);
  EPackageLimitExceeded = class(EPackageException);
  EPartTooLarge = class(EPackageLimitExceeded);
  EPackageTooLarge = class(EPackageLimitExceeded);
  ENestingTooDeep = class(EPackageLimitExceeded);
  ETooManySheets = class(EPackageLimitExceeded);

  EWordDocumentException = class(EOfficeDocumentException);
  EExcelWorkbookException = class(EOfficeDocumentException);

  ENotImplemented = class(EOfficeDocumentException);

implementation

end.
