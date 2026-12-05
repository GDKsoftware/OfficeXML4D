unit Office4D.Tests.SlideReview;

interface

type
  /// <summary>
  /// Writes every slide of a deck as the HTML TPowerPointSlideHtml renders,
  /// so review-slides.ps1 can screenshot it next to PowerPoint's own export.
  /// Usage: SlideReview deck.pptx output-folder. Writes slide-01.html, ...
  /// and warnings.txt (slide number, tab, warning) into the folder.
  /// </summary>
  TSlideReview = class
  private
    class procedure WriteSlides(const DeckPath, OutputFolder: string); static;
  public
    class function Run: Integer; static;
  end;

implementation

uses
  System.SysUtils,
  System.IOUtils,
  System.Classes,
  Office4D.PowerPoint,
  Office4D.PowerPoint.SlideHtml;

const
  ExpectedParameters = 2;
  UsageText = 'Usage: SlideReview deck.pptx output-folder';
  SlideFileFormat = 'slide-%.2d.html';
  WarningsFile = 'warnings.txt';
  WarningLineFormat = '%d'#9'%s';
  ExitUsage = 2;

{ TSlideReview }

class function TSlideReview.Run: Integer;
begin
  const HasParameters = (ParamCount = ExpectedParameters);
  if not HasParameters then
  begin
    Writeln(ErrOutput, UsageText);
    Exit(ExitUsage);
  end;

  WriteSlides(ParamStr(1), ParamStr(2));
  Result := 0;
end;

class procedure TSlideReview.WriteSlides(const DeckPath, OutputFolder: string);
begin
  const Deck = TPowerPointPresentationFactory.CreatePresentation;
  Deck.LoadFromFile(DeckPath);
  TDirectory.CreateDirectory(OutputFolder);

  const Utf8 = TUTF8Encoding.Create(False);
  var WarningLines := TStringList.Create;
  try
    for var SlideIndex := 0 to Deck.SlideCount - 1 do
    begin
      var Warnings: TArray<TPowerPointSlideHtmlWarning>;
      const Html = TPowerPointSlideHtml.Render(Deck, SlideIndex, Warnings);
      const SlideFile = TPath.Combine(OutputFolder, Format(SlideFileFormat, [SlideIndex + 1]));
      TFile.WriteAllText(SlideFile, Html, Utf8);

      for var Warning in Warnings do
        WarningLines.Add(Format(WarningLineFormat, [SlideIndex + 1, Warning.Detail]));
    end;

    TFile.WriteAllText(TPath.Combine(OutputFolder, WarningsFile), WarningLines.Text, Utf8);
    Writeln(Format('%d slides, %d warnings', [Deck.SlideCount, WarningLines.Count]));
  finally
    WarningLines.Free;
    Utf8.Free;
  end;
end;

end.
