program Office4D.Tests;

{$APPTYPE CONSOLE}

{$STRONGLINKTYPES ON}

uses
  System.SysUtils,
  DUnitX.CommandLine.Options,
  DUnitX.Loggers.Console,
  DUnitX.Loggers.Xml.JUnit,
  DUnitX.Loggers.Xml.NUnit,
  DUnitX.TestFramework,
  Office4D.Types in '..\..\Source\Core\Office4D.Types.pas',
  Office4D.Errors in '..\..\Source\Core\Office4D.Errors.pas',
  Office4D.Package in '..\..\Source\Core\Office4D.Package.pas',
  Office4D.Relationships in '..\..\Source\Core\Office4D.Relationships.pas',
  Office4D.Xml in '..\..\Source\Core\Office4D.Xml.pas',
  Office4D.Metadata in '..\..\Source\Common\Office4D.Metadata.pas',
  Office4D.Word in '..\..\Source\Word\Office4D.Word.pas',
  Office4D.Word.Model in '..\..\Source\Word\Office4D.Word.Model.pas',
  Office4D.Word.Styles in '..\..\Source\Word\Office4D.Word.Styles.pas',
  Office4D.Word.Numbering in '..\..\Source\Word\Office4D.Word.Numbering.pas',
  Office4D.Word.Reader in '..\..\Source\Word\Office4D.Word.Reader.pas',
  Office4D.Word.Writer in '..\..\Source\Word\Office4D.Word.Writer.pas',
  Office4D.Word.Document in '..\..\Source\Word\Office4D.Word.Document.pas',
  Office4D.Excel in '..\..\Source\Excel\Office4D.Excel.pas',
  Office4D.Excel.Model in '..\..\Source\Excel\Office4D.Excel.Model.pas',
  Office4D.Excel.Reader in '..\..\Source\Excel\Office4D.Excel.Reader.pas',
  Office4D.Excel.Writer in '..\..\Source\Excel\Office4D.Excel.Writer.pas',
  Office4D.Excel.Workbook in '..\..\Source\Excel\Office4D.Excel.Workbook.pas',
  Office4D.PowerPoint in '..\..\Source\PowerPoint\Office4D.PowerPoint.pas',
  Office4D.PowerPoint.Model in '..\..\Source\PowerPoint\Office4D.PowerPoint.Model.pas',
  Office4D.PowerPoint.XmlChildren in '..\..\Source\PowerPoint\Office4D.PowerPoint.XmlChildren.pas',
  Office4D.PowerPoint.Parts in '..\..\Source\PowerPoint\Office4D.PowerPoint.Parts.pas',
  Office4D.PowerPoint.Theme in '..\..\Source\PowerPoint\Office4D.PowerPoint.Theme.pas',
  Office4D.PowerPoint.Colors in '..\..\Source\PowerPoint\Office4D.PowerPoint.Colors.pas',
  Office4D.PowerPoint.Fills in '..\..\Source\PowerPoint\Office4D.PowerPoint.Fills.pas',
  Office4D.PowerPoint.Layouts in '..\..\Source\PowerPoint\Office4D.PowerPoint.Layouts.pas',
  Office4D.PowerPoint.TextStyles in '..\..\Source\PowerPoint\Office4D.PowerPoint.TextStyles.pas',
  Office4D.PowerPoint.Paragraphs in '..\..\Source\PowerPoint\Office4D.PowerPoint.Paragraphs.pas',
  Office4D.PowerPoint.Tables in '..\..\Source\PowerPoint\Office4D.PowerPoint.Tables.pas',
  Office4D.PowerPoint.Css in '..\..\Source\PowerPoint\Office4D.PowerPoint.Css.pas',
  Office4D.PowerPoint.Reader in '..\..\Source\PowerPoint\Office4D.PowerPoint.Reader.pas',
  Office4D.PowerPoint.Writer in '..\..\Source\PowerPoint\Office4D.PowerPoint.Writer.pas',
  Office4D.PowerPoint.Presentation in '..\..\Source\PowerPoint\Office4D.PowerPoint.Presentation.pas',
  Office4D.PowerPoint.SlideHtml in '..\..\Source\PowerPoint\Office4D.PowerPoint.SlideHtml.pas',
  Office4D.Tests.Samples in 'Office4D.Tests.Samples.pas',
  Office4D.Tests.PackageBuilder in 'Office4D.Tests.PackageBuilder.pas',
  Office4D.Tests.Package in 'Office4D.Tests.Package.pas',
  Office4D.Tests.Relationships in 'Office4D.Tests.Relationships.pas',
  Office4D.Tests.Metadata in 'Office4D.Tests.Metadata.pas',
  Office4D.Tests.Word in 'Office4D.Tests.Word.pas',
  Office4D.Tests.Word.Write in 'Office4D.Tests.Word.Write.pas',
  Office4D.Tests.Word.AlternateContent in 'Office4D.Tests.Word.AlternateContent.pas',
  Office4D.Tests.Word.RunContent in 'Office4D.Tests.Word.RunContent.pas',
  Office4D.Tests.Xml in 'Office4D.Tests.Xml.pas',
  Office4D.Tests.PowerPoint.AlternateContent in 'Office4D.Tests.PowerPoint.AlternateContent.pas',
  Office4D.Tests.Excel in 'Office4D.Tests.Excel.pas',
  Office4D.Tests.Excel.Write in 'Office4D.Tests.Excel.Write.pas',
  Office4D.Tests.PowerPoint in 'Office4D.Tests.PowerPoint.pas',
  Office4D.Tests.Excel.BorderSides in 'Office4D.Tests.Excel.BorderSides.pas',
  Office4D.Tests.Excel.FontStyle in 'Office4D.Tests.Excel.FontStyle.pas',
  Office4D.Tests.Excel.FreezePanes in 'Office4D.Tests.Excel.FreezePanes.pas',
  Office4D.Tests.Excel.Notes in 'Office4D.Tests.Excel.Notes.pas',
  Office4D.Tests.Excel.RemoveSheet in 'Office4D.Tests.Excel.RemoveSheet.pas',
  Office4D.Tests.Excel.ClearColumnRow in 'Office4D.Tests.Excel.ClearColumnRow.pas',
  Office4D.Tests.Excel.DeleteColumnRow in 'Office4D.Tests.Excel.DeleteColumnRow.pas',
  Office4D.Tests.Excel.SharedFormulaParsing in 'Office4D.Tests.Excel.SharedFormulaParsing.pas',
  Office4D.Tests.Excel.UsedRange in 'Office4D.Tests.Excel.UsedRange.pas',
  Office4D.Tests.Excel.CachedValues in 'Office4D.Tests.Excel.CachedValues.pas',
  Office4D.Tests.Excel.InlineStrings in 'Office4D.Tests.Excel.InlineStrings.pas',
  Office4D.Tests.Excel.XmlShape in 'Office4D.Tests.Excel.XmlShape.pas',
  Office4D.Tests.Word.XmlShape in 'Office4D.Tests.Word.XmlShape.pas',
  Office4D.Tests.PowerPoint.XmlShape in 'Office4D.Tests.PowerPoint.XmlShape.pas',
  Office4D.Tests.Word.Sample in 'Office4D.Tests.Word.Sample.pas',
  Office4D.Tests.Word.Structure in 'Office4D.Tests.Word.Structure.pas',
  Office4D.Tests.PowerPoint.Sample in 'Office4D.Tests.PowerPoint.Sample.pas',
  Office4D.Tests.PowerPoint.Shapes in 'Office4D.Tests.PowerPoint.Shapes.pas',
  Office4D.Tests.PowerPoint.SlideHtml in 'Office4D.Tests.PowerPoint.SlideHtml.pas',
  Office4D.Tests.PowerPoint.Inheritance in 'Office4D.Tests.PowerPoint.Inheritance.pas',
  Office4D.Tests.PowerPoint.SampleFidelity in 'Office4D.Tests.PowerPoint.SampleFidelity.pas',
  Office4D.Tests.PowerPoint.SlideHtmlFidelity in 'Office4D.Tests.PowerPoint.SlideHtmlFidelity.pas';

var
  Runner: ITestRunner;
  Results: IRunResults;
  Logger: ITestLogger;
  XmlLogger: ITestLogger;
  UseJUnit: Boolean = False;

begin
  ReportMemoryLeaksOnShutdown := True;

  try
    TOptionsRegistry.RegisterOption<Boolean>('JUnit','','Write JUnit XML output instead of NUnit',
      procedure(Value: Boolean)
      begin
        UseJUnit := Value;
      end).HasValue := False;

    TDUnitX.CheckCommandLine;

    Runner := TDUnitX.CreateRunner;
    Runner.UseRTTI := True;

    Logger := TDUnitXConsoleLogger.Create(True);
    Runner.AddLogger(Logger);

    if UseJUnit then
      XmlLogger := TDUnitXXMLJUnitFileLogger.Create(TDUnitX.Options.XMLOutputFile)
    else
      XmlLogger := TDUnitXXMLNUnitFileLogger.Create(TDUnitX.Options.XMLOutputFile);
    Runner.AddLogger(XmlLogger);
    Runner.FailsOnNoAsserts := False;

    Results := Runner.Execute;

    if not Results.AllPassed then
      System.ExitCode := EXIT_ERRORS;

    {$IFNDEF CI}
    if TDUnitX.Options.ExitBehavior = TDUnitXExitBehavior.Pause then
    begin
      System.Write('Done.. press <Enter> key to quit.');
      System.Readln;
    end;
    {$ENDIF}
  except
    on E: Exception do
      System.Writeln(E.ClassName, ': ', E.Message);
  end;
end.
