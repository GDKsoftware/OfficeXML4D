unit Office4D.Tests.Word.PageNumber;

interface

uses
  DUnitX.TestFramework;

type
  [TestFixture]
  TWordPageNumberParagraphTests = class
  private
    const
      HeaderTextXml = '<w:p><w:r><w:t>Quarterly report</w:t></w:r></w:p>';
      WordingWithoutToken = 'No number here';

  public
    [Test]
    [TestCase('Default', 'Page {page} of {pages}')]
    [TestCase('Translated', 'Seite {page} von {pages}')]
    [TestCase('CountFirstAndEscapedText', '{pages} & {page}.')]
    [TestCase('NumberOnly', 'p. {page}')]
    [TestCase('FieldsWithoutText', '{page}{pages}')]
    procedure RoundTrip_PerFormat_RestoresFormatAndRemovesParagraph(const PageNumberFormat: string);

    [Test]
    procedure TryExtract_RightAlignedLineWithoutField_LeavesContent;

    [Test]
    procedure TryExtract_ContentWithoutParagraph_LeavesContent;
  end;

implementation

uses
  Office4D.Word.PageNumber;

{ TWordPageNumberParagraphTests }

procedure TWordPageNumberParagraphTests.RoundTrip_PerFormat_RestoresFormatAndRemovesParagraph(const PageNumberFormat: string);
begin
  const ParagraphXml = TWordPageNumberParagraph.BuildXml(PageNumberFormat);
  const Content      = HeaderTextXml + ParagraphXml;

  var RestoredFormat: string;
  var RemainingContent: string;
  const IsFound = TWordPageNumberParagraph.TryExtract(Content, RestoredFormat, RemainingContent);

  Assert.IsTrue(IsFound);
  Assert.AreEqual(PageNumberFormat, RestoredFormat);
  Assert.AreEqual(HeaderTextXml, RemainingContent);
end;

procedure TWordPageNumberParagraphTests.TryExtract_RightAlignedLineWithoutField_LeavesContent;
begin
  const Content = TWordPageNumberParagraph.BuildXml(WordingWithoutToken);

  var RestoredFormat: string;
  var RemainingContent: string;
  const IsFound = TWordPageNumberParagraph.TryExtract(Content, RestoredFormat, RemainingContent);

  Assert.IsFalse(IsFound);
  Assert.AreEqual(Content, RemainingContent);
end;

procedure TWordPageNumberParagraphTests.TryExtract_ContentWithoutParagraph_LeavesContent;
begin
  var RestoredFormat: string;
  var RemainingContent: string;
  const IsFound = TWordPageNumberParagraph.TryExtract(HeaderTextXml, RestoredFormat, RemainingContent);

  Assert.IsFalse(IsFound);
  Assert.AreEqual(HeaderTextXml, RemainingContent);
end;

end.
