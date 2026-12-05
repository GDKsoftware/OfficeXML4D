unit Office4D.Tests.Samples;

interface

Uses
  System.SysUtils,
  System.IOUtils;

Type
  TOffice4DTests = Class
  protected
    function GetSamplesPath: string;
    function GetWordSamplePath: string;
    function GetExcelSamplePath: string;
  end;

implementation

function TOffice4DTests.GetSamplesPath: string;
begin
  const ExeFolder = TPath.GetDirectoryName(ParamStr(0));
  const RelativeSamples = string.Join(TPath.DirectorySeparatorChar, ['..', '..', '..', 'Samples']);
  Result := TPath.GetFullPath(TPath.Combine(ExeFolder, RelativeSamples));
end;

function TOffice4DTests.GetWordSamplePath: string;
begin
  Result := TPath.Combine(TPath.Combine(GetSamplesPath, 'Word'), 'simple_word.docx');
end;

function TOffice4DTests.GetExcelSamplePath: string;
begin
  Result := TPath.Combine(TPath.Combine(GetSamplesPath, 'Excel'), 'excel.xlsx');
end;

end.
