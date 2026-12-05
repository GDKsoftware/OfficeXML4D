unit Office4D.Tests.PowerPoint.Sample;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.PowerPoint,
  Office4D.Tests.Samples;

type
  /// <summary>
  /// Reads decks that PowerPoint itself saved: two sections, a title slide,
  /// a title-and-content slide whose placeholders take their position from
  /// the layout, a table, a picture next to a group of two text boxes, and
  /// speaker notes on every slide; once at 16:9 and once at 4:3.
  /// </summary>
  [TestFixture]
  TPowerPointSampleDeckTests = class(TOffice4DTests)
  private
    FDeck: IPowerPointPresentation;

    function LoadDeck(const FileName: string): IPowerPointPresentation;
    function FindShape(const Slide: IPowerPointSlide; const Name: string): IPowerPointShape;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Sections_SampleDeck_ReadsNamesAndFirstSlides;

    [Test]
    procedure Notes_SampleDeck_ReadsSpeakerNotes;

    [Test]
    procedure Picture_SampleDeck_HasBytesExtensionAndPosition;

    [Test]
    procedure Table_SampleDeck_ReadsCellText;

    [Test]
    procedure Group_SampleDeck_ReadsTextOfGroupedShapes;

    [Test]
    procedure Shapes_PictureSlide_AreInReadingOrder;

    [Test]
    procedure Shapes_LayoutPlaceholders_HaveNoOwnGeometry;

    [Test]
    procedure SlideSize_SampleDecks_ReadsWidescreenAndStandard;

    [Test]
    procedure Save_SampleDeck_KeepsTitlesAndTextOnce;
  end;

implementation

uses
  DUnitX.Exceptions;

const
  SampleFolder = 'PowerPoint';
  WidescreenSample = 'sections_table_picture_group_notes.pptx';
  StandardSample = 'sections_table_picture_group_notes_4x3.pptx';
  PngSignature: array[0..3] of Byte = ($89, $50, $4E, $47);

  ContentSlide = 1;
  TableSlide = 2;
  PictureSlide = 3;

{ TPowerPointSampleDeckTests }

procedure TPowerPointSampleDeckTests.Setup;
begin
  FDeck := LoadDeck(WidescreenSample);
end;

procedure TPowerPointSampleDeckTests.TearDown;
begin
  FDeck := nil;
end;

function TPowerPointSampleDeckTests.LoadDeck(const FileName: string): IPowerPointPresentation;
begin
  const SamplePath = TPath.Combine(TPath.Combine(GetSamplesPath, SampleFolder), FileName);
  Result := TPowerPointPresentationFactory.CreatePresentation;
  Result.LoadFromFile(SamplePath);
end;

function TPowerPointSampleDeckTests.FindShape(const Slide: IPowerPointSlide; const Name: string): IPowerPointShape;
begin
  for var Index := 0 to Slide.ShapeCount - 1 do
  begin
    if Slide.Shapes[Index].Name = Name then
      Exit(Slide.Shapes[Index]);
  end;

  raise ETestFailure.CreateFmt('No shape named "%s"', [Name]);
end;

procedure TPowerPointSampleDeckTests.Sections_SampleDeck_ReadsNamesAndFirstSlides;
begin
  Assert.AreEqual(2, FDeck.SectionCount);

  Assert.AreEqual('Inleiding', FDeck.Sections[0].Name);
  Assert.AreEqual(0, FDeck.Sections[0].FirstSlideIndex);
  Assert.AreEqual(2, FDeck.Sections[0].SlideCount);

  Assert.AreEqual('Verdieping', FDeck.Sections[1].Name);
  Assert.AreEqual(2, FDeck.Sections[1].FirstSlideIndex);
  Assert.AreEqual(2, FDeck.Sections[1].SlideCount);
end;

procedure TPowerPointSampleDeckTests.Notes_SampleDeck_ReadsSpeakerNotes;
begin
  Assert.AreEqual('Welkom en introductie.', FDeck.Slides[0].Notes);
  Assert.AreEqual('Noem hier de drie redenen.', FDeck.Slides[ContentSlide].Notes);
  Assert.AreEqual('De tabel telt de minuten per hoofdstuk.', FDeck.Slides[TableSlide].Notes);
end;

procedure TPowerPointSampleDeckTests.Picture_SampleDeck_HasBytesExtensionAndPosition;
begin
  const Slide = FDeck.Slides[PictureSlide];
  var Picture: IPowerPointShape := nil;
  for var Index := 0 to Slide.ShapeCount - 1 do
  begin
    if Slide.Shapes[Index].Kind = TPowerPointShapeKind.Picture then
      Picture := Slide.Shapes[Index];
  end;

  Assert.IsNotNull(Picture, 'The slide has a picture');
  Assert.AreEqual('png', Picture.Picture.Extension);
  for var Index := 0 to High(PngSignature) do
    Assert.AreEqual<Byte>(PngSignature[Index], Picture.Picture.Data[Index]);

  Assert.IsTrue(Picture.HasGeometry);
  Assert.AreEqual<Int64>(762000, Picture.Bounds.X);
  Assert.AreEqual<Int64>(1905000, Picture.Bounds.Y);
  Assert.AreEqual<Int64>(3048000, Picture.Bounds.Width);
  Assert.AreEqual<Int64>(1905000, Picture.Bounds.Height);
end;

procedure TPowerPointSampleDeckTests.Table_SampleDeck_ReadsCellText;
begin
  const Shape = FindShape(FDeck.Slides[TableSlide], 'Table 2');

  Assert.AreEqual(Ord(TPowerPointShapeKind.Table), Ord(Shape.Kind));
  Assert.AreEqual(3, Shape.Table.RowCount);
  Assert.AreEqual(2, Shape.Table.ColCount);
  Assert.AreEqual('Minuten', Shape.Table.CellText[0, 1]);
  Assert.AreEqual('Verdieping', Shape.Table.CellText[2, 0]);
  Assert.AreEqual('12', Shape.Table.CellText[2, 1]);
end;

procedure TPowerPointSampleDeckTests.Group_SampleDeck_ReadsTextOfGroupedShapes;
begin
  const Slide = FDeck.Slides[PictureSlide];

  const Left = FindShape(Slide, 'Vak A');
  const Right = FindShape(Slide, 'Vak B');

  Assert.AreEqual('Groep links', Left.Text);
  Assert.AreEqual('Groep rechts', Right.Text);
  Assert.AreEqual<Int64>(4572000, Right.Bounds.X);
  Assert.AreEqual<Int64>(2794000, Right.Bounds.Y);
end;

procedure TPowerPointSampleDeckTests.Shapes_PictureSlide_AreInReadingOrder;
begin
  const Slide = FDeck.Slides[PictureSlide];

  Assert.AreEqual(4, Slide.ShapeCount);
  Assert.AreEqual('title', Slide.Shapes[0].PlaceholderType);
  Assert.AreEqual('Beeld en groep', Slide.Shapes[0].Text);
  Assert.AreEqual(Ord(TPowerPointShapeKind.Picture), Ord(Slide.Shapes[1].Kind));
  Assert.AreEqual('Vak A', Slide.Shapes[2].Name);
  Assert.AreEqual('Vak B', Slide.Shapes[3].Name);
end;

procedure TPowerPointSampleDeckTests.Shapes_LayoutPlaceholders_HaveNoOwnGeometry;
begin
  const Slide = FDeck.Slides[ContentSlide];

  Assert.AreEqual(2, Slide.ShapeCount);
  Assert.AreEqual('title', Slide.Shapes[0].PlaceholderType);
  Assert.IsFalse(Slide.Shapes[0].HasGeometry);
  Assert.AreEqual('body', Slide.Shapes[1].PlaceholderType);
  Assert.AreEqual(1, Slide.Shapes[1].PlaceholderIndex);
  Assert.IsFalse(Slide.Shapes[1].HasGeometry);
  Assert.AreEqual(3, Slide.Shapes[1].ParagraphCount);
  Assert.AreEqual('Tweede punt', Slide.Shapes[1].Paragraphs[1].Text);
end;

procedure TPowerPointSampleDeckTests.SlideSize_SampleDecks_ReadsWidescreenAndStandard;
begin
  const Standard = LoadDeck(StandardSample);

  Assert.AreEqual<Int64>(12192000, FDeck.SlideSize.Width);
  Assert.AreEqual<Int64>(6858000, FDeck.SlideSize.Height);
  Assert.AreEqual<Int64>(9144000, Standard.SlideSize.Width);
  Assert.AreEqual<Int64>(6858000, Standard.SlideSize.Height);
end;

procedure TPowerPointSampleDeckTests.Save_SampleDeck_KeepsTitlesAndTextOnce;
begin
  const SavedFile = TPath.Combine(TPath.GetTempPath, 'saved_deck_' + TGUID.NewGuid.ToString + '.pptx');
  try
    FDeck.SaveToFile(SavedFile);
    const Saved = TPowerPointPresentationFactory.CreatePresentation;
    Saved.LoadFromFile(SavedFile);

    Assert.AreEqual(FDeck.SlideCount, Saved.SlideCount);
    for var SlideIndex := 0 to FDeck.SlideCount - 1 do
    begin
      const Original = FDeck.Slides[SlideIndex];
      const SavedSlide = Saved.Slides[SlideIndex];
      Assert.AreEqual(Original.Title, SavedSlide.Title);
      Assert.AreEqual(Original.Text, SavedSlide.Text);
      Assert.AreEqual(Original.ParagraphCount, SavedSlide.ParagraphCount);
    end;
  finally
    if TFile.Exists(SavedFile) then
      TFile.Delete(SavedFile);
  end;
end;

end.
