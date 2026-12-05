program SlideReview;

{$APPTYPE CONSOLE}

{$R *.res}

uses
  System.SysUtils,
  Office4D.Tests.SlideReview in 'Office4D.Tests.SlideReview.pas';

begin
  try
    ExitCode := TSlideReview.Run;
  except
    on E: Exception do
    begin
      Writeln(ErrOutput, Format('%s: %s', [E.ClassName, E.Message]));
      ExitCode := 1;
    end;
  end;
end.
