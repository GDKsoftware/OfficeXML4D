unit Office4D.Tests.Word.Sample;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Word,
  Office4D.Tests.Samples;

type
  /// <summary>
  /// Reads a document that Word itself saved, with the style ids a Dutch
  /// Word writes (Kop1, Kop2, Standaard): two heading levels, a bulleted and
  /// a numbered list, a table between two paragraphs and an inline picture.
  /// The sample is generated through Word automation, so these tests pin the
  /// reader to what Word really writes rather than to hand-made XML.
  /// </summary>
  [TestFixture]
  TWordSampleDocumentTests = class(TOffice4DTests)
  private
    FDoc: IWordDocument;

    function FindParagraph(const Text: string): IWordParagraph;
    function BodySignature: string;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Body_SampleDocument_ListsItemsInDocumentOrder;

    [Test]
    procedure Body_TableBetweenParagraphs_KeepsItsPlace;

    [Test]
    procedure Paragraphs_TableCellParagraphs_AreLeftOut;

    [Test]
    procedure Tables_SampleTable_ReadsCellText;

    [Test]
    [TestCase('Kop1 first', 'Inleiding,0')]
    [TestCase('Kop1 second', 'Gegevens,0')]
    [TestCase('Kop2 first', 'Opsommingen,1')]
    [TestCase('Kop2 second', 'Afbeelding,1')]
    [TestCase('Body', 'Voor de tabel.,-1')]
    [TestCase('List item', 'Lezen,-1')]
    procedure OutlineLevel_DutchHeadingStyles_FollowsStyle(const Text: string; const Expected: Integer);

    [Test]
    procedure StyleId_DutchHeading_IsLocalizedId;

    [Test]
    [TestCase('Bullet', 'Klein beginnen,1')]
    [TestCase('Numbered', 'Lezen,2')]
    [TestCase('Body', 'Drie dingen om te onthouden:,0')]
    procedure ListStyle_SampleLists_FollowNumberingDefinitions(const Text: string; const Expected: Integer);

    [Test]
    procedure RunImage_InlinePicture_HasBytesAndExtension;

    [Test]
    procedure Text_SampleDocument_HasTableTextInItsPlace;
  end;

implementation

uses
  DUnitX.Exceptions;

const
  SampleFolder = 'Word';
  SampleFile = 'dutch_headings_lists_table_picture.docx';
  PngSignature: array[0..3] of Byte = ($89, $50, $4E, $47);

  ParagraphMark = 'P';
  TableMark = 'T';

{ TWordSampleDocumentTests }

procedure TWordSampleDocumentTests.Setup;
begin
  const SamplePath = TPath.Combine(TPath.Combine(GetSamplesPath, SampleFolder), SampleFile);
  FDoc := TWordDocumentFactory.CreateDocument;
  FDoc.LoadFromFile(SamplePath);
end;

procedure TWordSampleDocumentTests.TearDown;
begin
  FDoc := nil;
end;

function TWordSampleDocumentTests.FindParagraph(const Text: string): IWordParagraph;
begin
  for var Index := 0 to FDoc.ParagraphCount - 1 do
  begin
    if FDoc.Paragraphs[Index].Text = Text then
      Exit(FDoc.Paragraphs[Index]);
  end;

  raise ETestFailure.CreateFmt('No paragraph with text "%s"', [Text]);
end;

function TWordSampleDocumentTests.BodySignature: string;
begin
  Result := '';
  for var Item in FDoc.Body do
  begin
    if Item.Kind = TWordBodyItemKind.Table then
      Result := Result + TableMark
    else
      Result := Result + ParagraphMark;
  end;
end;

procedure TWordSampleDocumentTests.Body_SampleDocument_ListsItemsInDocumentOrder;
begin
  const Expected = 'PPPPPPPPPPPPP' + 'T' + 'PPPP';

  const Actual = BodySignature;

  Assert.AreEqual(Expected, Actual);
  Assert.AreEqual('Inleiding', FDoc.Body[0].Paragraph.Text);
  Assert.AreEqual('Einde.', FDoc.Body[High(FDoc.Body)].Paragraph.Text);
end;

procedure TWordSampleDocumentTests.Body_TableBetweenParagraphs_KeepsItsPlace;
begin
  const Body = FDoc.Body;
  const TableIndex = BodySignature.IndexOf(TableMark);

  Assert.AreEqual('Voor de tabel.', Body[TableIndex - 1].Paragraph.Text);
  Assert.AreEqual('Hoofdstuk', Body[TableIndex].Table.Cells[0, 0].Text);
  Assert.AreEqual('Na de tabel.', Body[TableIndex + 1].Paragraph.Text);
end;

procedure TWordSampleDocumentTests.Text_SampleDocument_HasTableTextInItsPlace;
begin
  const Text = FDoc.Text;
  const BeforeTable = Text.IndexOf('Voor de tabel.');
  const CellText = Text.IndexOf('Woorden');
  const AfterTable = Text.IndexOf('Na de tabel.');

  Assert.IsTrue(BeforeTable >= 0);
  Assert.IsTrue(CellText > BeforeTable);
  Assert.IsTrue(AfterTable > CellText);
end;

procedure TWordSampleDocumentTests.Paragraphs_TableCellParagraphs_AreLeftOut;
begin
  const ExpectedCount = 17;

  Assert.AreEqual(ExpectedCount, FDoc.ParagraphCount);
  for var Index := 0 to FDoc.ParagraphCount - 1 do
  begin
    const Text = FDoc.Paragraphs[Index].Text;
    Assert.AreNotEqual('Hoofdstuk', Text);
    Assert.AreNotEqual('1200', Text);
  end;
end;

procedure TWordSampleDocumentTests.Tables_SampleTable_ReadsCellText;
begin
  Assert.AreEqual(1, FDoc.TableCount);

  const Table = FDoc.Tables[0];

  Assert.AreEqual(3, Table.RowCount);
  Assert.AreEqual(2, Table.ColCount);
  Assert.AreEqual('Woorden', Table.Cells[0, 1].Text);
  Assert.AreEqual('Gegevens', Table.Cells[2, 0].Text);
  Assert.AreEqual('800', Table.Cells[2, 1].Text);
end;

procedure TWordSampleDocumentTests.OutlineLevel_DutchHeadingStyles_FollowsStyle(const Text: string; const Expected: Integer);
begin
  const Actual = FindParagraph(Text).OutlineLevel;

  Assert.AreEqual(Expected, Actual);
end;

procedure TWordSampleDocumentTests.StyleId_DutchHeading_IsLocalizedId;
begin
  Assert.AreEqual('Kop1', FindParagraph('Inleiding').StyleId);
  Assert.AreEqual('Kop2', FindParagraph('Opsommingen').StyleId);
end;

procedure TWordSampleDocumentTests.ListStyle_SampleLists_FollowNumberingDefinitions(const Text: string; const Expected: Integer);
begin
  const Actual: Integer = Ord(FindParagraph(Text).ListStyle);

  Assert.AreEqual(Expected, Actual);
end;

procedure TWordSampleDocumentTests.RunImage_InlinePicture_HasBytesAndExtension;
begin
  var ImageRun: IWordRun := nil;
  for var Index := 0 to FDoc.ParagraphCount - 1 do
  begin
    const Para = FDoc.Paragraphs[Index];
    for var RunIndex := 0 to Para.RunCount - 1 do
    begin
      if Para.Runs[RunIndex].HasImage then
        ImageRun := Para.Runs[RunIndex];
    end;
  end;

  Assert.IsNotNull(ImageRun, 'The sample has an inline picture');

  const Image = ImageRun.Image;
  Assert.AreEqual('png', Image.Extension);
  Assert.IsTrue(Length(Image.Data) > Length(PngSignature));
  for var Index := 0 to High(PngSignature) do
    Assert.AreEqual<Byte>(PngSignature[Index], Image.Data[Index]);
  Assert.IsTrue(Image.Width > 0, 'Width comes from wp:extent');
  Assert.IsTrue(Image.Height > 0, 'Height comes from wp:extent');
end;

end.
