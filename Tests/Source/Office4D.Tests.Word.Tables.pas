unit Office4D.Tests.Word.Tables;

interface

uses
  System.SysUtils,
  System.IOUtils,
  DUnitX.TestFramework,
  Office4D.Word;

type
  [TestFixture]
  TWordTablesTests = class
  private
    FDoc: IWordDocument;
    FTempFile: string;

    function SavedPart(const PartName: string): string;
    function CountOf(const Needle, Haystack: string): Integer;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure Table_AddedBetweenParagraphs_IsWrittenBetweenThem;

    [Test]
    procedure Table_AddedBeforeAnyParagraph_IsWrittenFirst;

    [Test]
    procedure Table_AddedLast_IsFollowedByAParagraph;

    [Test]
    procedure TwoTables_Adjacent_AreSeparatedByAParagraph;

    [Test]
    procedure HeaderRows_Default_WritesNoRowProperties;

    [Test]
    procedure HeaderRows_Set_MarksOnlyThoseRows;

    [Test]
    procedure HeaderRows_BeyondRowCount_IsClamped;

    [Test]
    procedure KeepRowsIntact_Set_MarksEveryRow;

    [Test]
    procedure CellFormatting_Default_WritesPlainRun;

    [Test]
    procedure CellParagraph_Always_HasNoSpacing;

    [Test]
    procedure CellFormatting_Set_WritesRunAndParagraphProperties;

    [Test]
    procedure CellText_LeadingSpaces_ArePreserved;

    [Test]
    procedure Footer_ShowPageNumber_WritesPageFields;

    [Test]
    procedure Footer_ShowPageNumberWithoutText_StillWritesFooter;

    [Test]
    procedure Header_ShowPageNumber_WritesPageFields;

    [Test]
    procedure Footer_PageNumberAndText_RoundTrip;

    [Test]
    procedure Borders_Box_WritesTheInsideBordersAsNil;

    [Test]
    procedure Borders_All_WritesNoNil;

    [Test]
    procedure Borders_None_WritesNoBordersElement;

    [Test]
    procedure KeepWithNext_Set_WritesKeepNextBeforeOtherProperties;

    [Test]
    procedure KeepWithNext_Default_WritesNothing;

    [Test]
    procedure ParagraphShading_Set_WritesShdBeforeSpacing;

    [Test]
    procedure ParagraphBorder_Set_WritesBoxWithSpaceBeforeShading;

    [Test]
    procedure ParagraphShadingAndBorder_Default_WriteNothing;

    [Test]
    procedure ParagraphBorderSpace_IsClamped;

    [Test]
    procedure Spacing_Set_WritesZeroBeforeAndAfterToo;

    [Test]
    procedure CellRunProperties_AreInSchemaOrder;

    [Test]
    procedure RunProperties_AreInSchemaOrder;

    [Test]
    procedure Table_NegativeAnchorIndex_IsStillWritten;

    [Test]
    procedure PageNumberFormat_Translated_IsWritten;

    [Test]
    procedure PageNumberFormat_Translated_RoundTrips;

    [Test]
    procedure PageNumberFormat_Empty_RestoresTheDefault;

    [Test]
    procedure Table_WithoutColumnWidths_WritesGridColumnPerColumn;

    [Test]
    procedure Table_FewerColumnWidthsThanColumns_WritesWidthWhereKnown;
  end;

implementation

uses
  System.Classes,
  Office4D.Package,
  Office4D.Word.Model;

{ TWordTablesTests }

procedure TWordTablesTests.Setup;
begin
  FDoc := TWordDocumentFactory.CreateDocument;
  FTempFile := TPath.Combine(TPath.GetTempPath, 'test_tables_' + TGUID.NewGuid.ToString + '.docx');
end;

procedure TWordTablesTests.TearDown;
begin
  FDoc := nil;
  if TFile.Exists(FTempFile) then
    TFile.Delete(FTempFile);
end;

function TWordTablesTests.SavedPart(const PartName: string): string;
begin
  FDoc.SaveToFile(FTempFile);

  var Package := TOXMLPackage.Create;
  try
    Package.Open(FTempFile);
    Result := Package.GetPartContent(PartName);
  finally
    Package.Free;
  end;
end;

function TWordTablesTests.CountOf(const Needle, Haystack: string): Integer;
begin
  Result := 0;
  var Start := 1;
  while True do
  begin
    var Found := Pos(Needle, Haystack, Start);
    if Found = 0 then
      Exit;
    Inc(Result);
    Start := Found + Length(Needle);
  end;
end;

procedure TWordTablesTests.Table_AddedBetweenParagraphs_IsWrittenBetweenThem;
begin
  FDoc.AddParagraph.AddRun('Before');
  FDoc.AddTable(1, 1).Cells[0, 0].Text := 'InTable';
  FDoc.AddParagraph.AddRun('After');

  var DocXml := SavedPart('word/document.xml');

  var BeforePos := Pos('>Before<', DocXml);
  var TablePos := Pos('<w:tbl>', DocXml);
  var AfterPos := Pos('>After<', DocXml);
  Assert.IsTrue((BeforePos > 0) and (TablePos > BeforePos) and (AfterPos > TablePos),
    'Order should be Before, table, After');
end;

procedure TWordTablesTests.Table_AddedBeforeAnyParagraph_IsWrittenFirst;
begin
  FDoc.AddTable(1, 1).Cells[0, 0].Text := 'InTable';
  FDoc.AddParagraph.AddRun('After');

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:tbl>', DocXml) < Pos('>After<', DocXml), 'Table should come before the paragraph');
end;

procedure TWordTablesTests.Table_AddedLast_IsFollowedByAParagraph;
begin
  FDoc.AddParagraph.AddRun('Intro');
  FDoc.AddTable(1, 1);

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('</w:tbl><w:p/>', DocXml) > 0, 'A table that ends the body needs a paragraph after it');
end;

procedure TWordTablesTests.TwoTables_Adjacent_AreSeparatedByAParagraph;
begin
  FDoc.AddParagraph.AddRun('Intro');
  FDoc.AddTable(1, 1);
  FDoc.AddTable(1, 1);

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(2, CountOf('<w:tbl>', DocXml), 'Both tables should be written');
  Assert.IsTrue(Pos('</w:tbl><w:p/><w:tbl>', DocXml) > 0, 'Adjacent tables should have a paragraph between them');
end;

procedure TWordTablesTests.HeaderRows_Default_WritesNoRowProperties;
begin
  FDoc.AddTable(3, 2);

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(0, CountOf('<w:trPr>', DocXml), 'A default table should write no row properties');
end;

procedure TWordTablesTests.HeaderRows_Set_MarksOnlyThoseRows;
begin
  var Table := FDoc.AddTable(4, 2);
  Table.HeaderRows := 2;

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(2, CountOf('<w:tblHeader/>', DocXml), 'Two rows should repeat');
  Assert.AreEqual(0, CountOf('<w:cantSplit/>', DocXml), 'Header rows alone should not set cantSplit');
  Assert.AreEqual(2, CountOf('<w:trPr>', DocXml), 'Only the header rows should have row properties');
  Assert.AreEqual(4, CountOf('<w:tr>', DocXml), 'All four rows should be written');
end;

procedure TWordTablesTests.HeaderRows_BeyondRowCount_IsClamped;
begin
  var Table := FDoc.AddTable(2, 1);
  Table.HeaderRows := 9;

  Assert.AreEqual(2, Table.HeaderRows, 'HeaderRows should not exceed the row count');

  Table.HeaderRows := -1;

  Assert.AreEqual(0, Table.HeaderRows, 'HeaderRows should not be negative');
end;

procedure TWordTablesTests.KeepRowsIntact_Set_MarksEveryRow;
begin
  var Table := FDoc.AddTable(3, 1);
  Table.KeepRowsIntact := True;

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(3, CountOf('<w:cantSplit/>', DocXml), 'Every row should be marked cantSplit');
  Assert.AreEqual(0, CountOf('<w:tblHeader/>', DocXml), 'No row should repeat');
end;

procedure TWordTablesTests.CellFormatting_Default_WritesPlainRun;
begin
  FDoc.AddTable(1, 1).Cells[0, 0].Text := 'Plain';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:r><w:t xml:space="preserve">Plain</w:t></w:r></w:p>', DocXml) > 0,
    'An unformatted cell should write a bare run');
  Assert.IsTrue(Pos('<w:jc ', DocXml) = 0, 'An unformatted cell should not set alignment');
end;

procedure TWordTablesTests.CellParagraph_Always_HasNoSpacing;
begin
  FDoc.AddTable(1, 1).Cells[0, 0].Text := 'Plain';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>', DocXml) > 0,
    'A cell paragraph should have zero space before and after');
end;

procedure TWordTablesTests.CellFormatting_Set_WritesRunAndParagraphProperties;
begin
  var Cell := FDoc.AddTable(1, 1).Cells[0, 0];
  Cell.Text := '42';
  Cell.Bold := True;
  Cell.Italic := True;
  Cell.Alignment := TParagraphAlignment.Right;
  Cell.FontName := 'Consolas';
  Cell.FontSize := 18;
  Cell.FontColor := 'FF0000';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:jc w:val="right"/>', DocXml) > 0, 'Should right-align the paragraph');
  Assert.IsTrue(Pos('<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>', DocXml) > 0, 'Should set the font');
  Assert.IsTrue(Pos('<w:b/>', DocXml) > 0, 'Should be bold');
  Assert.IsTrue(Pos('<w:i/>', DocXml) > 0, 'Should be italic');
  Assert.IsTrue(Pos('<w:sz w:val="18"/>', DocXml) > 0, 'Should set the size');
  Assert.IsTrue(Pos('<w:color w:val="FF0000"/>', DocXml) > 0, 'Should set the color');
end;

procedure TWordTablesTests.CellText_LeadingSpaces_ArePreserved;
begin
  FDoc.AddTable(1, 1).Cells[0, 0].Text := '    Indented';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('xml:space="preserve">    Indented<', DocXml) > 0, 'Leading spaces should survive');
end;

procedure TWordTablesTests.Footer_ShowPageNumber_WritesPageFields;
begin
  FDoc.AddParagraph.AddRun('Body');
  FDoc.Footer.Text := 'Quarterly report';
  FDoc.Footer.ShowPageNumber := True;

  var FooterXml := SavedPart('word/footer1.xml');

  Assert.IsTrue(Pos('Quarterly report', FooterXml) > 0, 'Footer text should be kept');
  Assert.IsTrue(Pos('w:instr=" PAGE "', FooterXml) > 0, 'Should have a PAGE field');
  Assert.IsTrue(Pos('w:instr=" NUMPAGES "', FooterXml) > 0, 'Should have a NUMPAGES field');
end;

procedure TWordTablesTests.Footer_ShowPageNumberWithoutText_StillWritesFooter;
begin
  FDoc.AddParagraph.AddRun('Body');
  FDoc.Footer.ShowPageNumber := True;

  var FooterXml := SavedPart('word/footer1.xml');

  Assert.IsTrue(Pos('w:instr=" PAGE "', FooterXml) > 0, 'A footer with only a page number should be written');

  var DocXml := SavedPart('word/document.xml');
  Assert.IsTrue(Pos('<w:footerReference', DocXml) > 0, 'The section should reference the footer');
end;

procedure TWordTablesTests.Header_ShowPageNumber_WritesPageFields;
begin
  FDoc.AddParagraph.AddRun('Body');
  FDoc.Header.ShowPageNumber := True;

  var HeaderXml := SavedPart('word/header1.xml');

  Assert.IsTrue(Pos('w:instr=" PAGE "', HeaderXml) > 0, 'Should have a PAGE field in the header');
end;

procedure TWordTablesTests.Footer_PageNumberAndText_RoundTrip;
begin
  FDoc.AddParagraph.AddRun('Body');
  FDoc.Footer.Text := 'Quarterly report';
  FDoc.Footer.ShowPageNumber := True;
  FDoc.SaveToFile(FTempFile);

  var Doc2 := TWordDocumentFactory.CreateDocument;
  Doc2.LoadFromFile(FTempFile);

  Assert.AreEqual('Quarterly report', Doc2.Footer.Text, 'The page number should not leak into the text');
  Assert.IsTrue(Doc2.Footer.ShowPageNumber, 'The page number flag should be restored');
end;

procedure TWordTablesTests.Borders_Box_WritesTheInsideBordersAsNil;
begin
  var Table := FDoc.AddTable(2, 2);
  Table.Borders := TTableBorders.Box(TTableBorder.Create(TBorderStyle.Single, 4, 'BFBFBF'));

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>', DocXml) > 0,
    'The inside borders should be written, as nil');
  Assert.IsTrue(Pos('<w:top w:val="single"', DocXml) > 0, 'The outer box should still be written');
end;

procedure TWordTablesTests.Borders_All_WritesNoNil;
begin
  var Table := FDoc.AddTable(2, 2);
  Table.Borders := TTableBorders.All(TTableBorder.Create(TBorderStyle.Single, 4, '000000'));

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(0, CountOf('w:val="nil"', DocXml), 'A table with every border should write no nil');
end;

procedure TWordTablesTests.Borders_None_WritesNoBordersElement;
begin
  var Table := FDoc.AddTable(2, 2);
  Table.Borders := TTableBorders.None;

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(0, CountOf('<w:tblBorders>', DocXml), 'A table with no borders writes no borders element');
end;

procedure TWordTablesTests.KeepWithNext_Set_WritesKeepNextBeforeOtherProperties;
begin
  var Para := FDoc.AddParagraph;
  Para.AddRun('Heading');
  Para.KeepWithNext := True;
  Para.Alignment := TParagraphAlignment.Center;

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr>', DocXml) > 0,
    'keepNext should come first in the paragraph properties');
end;

procedure TWordTablesTests.KeepWithNext_Default_WritesNothing;
begin
  FDoc.AddParagraph.AddRun('Body');

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(0, CountOf('<w:keepNext/>', DocXml), 'No paragraph should keep with next by default');
end;

procedure TWordTablesTests.ParagraphShading_Set_WritesShdBeforeSpacing;
begin
  var Para := FDoc.AddParagraph;
  Para.AddRun('code');
  Para.Shading := 'F2F2F2';
  Para.LineSpacing := TLineSpacing.Create(0, TLineSpacingRule.Auto, 0, 0);
  Para.Indent := TParagraphIndent.Create(120, 0, 0);

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>', DocXml) > 0, 'Should write the shading');
  Assert.IsTrue(Pos('<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/><w:ind', DocXml) > 0,
    'The shading comes before the indent');
end;

procedure TWordTablesTests.ParagraphBorder_Set_WritesBoxWithSpaceBeforeShading;
begin
  var Para := FDoc.AddParagraph;
  Para.AddRun('code');
  Para.Border := TTableBorder.Create(TBorderStyle.Single, 4, 'BFBFBF');
  Para.BorderSpace := 4;
  Para.Shading := 'F2F2F2';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:pBdr><w:top w:val="single" w:sz="4" w:color="BFBFBF" w:space="4"/>', DocXml) > 0,
    'Should write the top side with its space');
  Assert.AreEqual(4, CountOf(' w:space="4"/>', DocXml), 'All four sides carry the space');
  Assert.IsTrue(Pos('</w:pBdr><w:shd', DocXml) > 0, 'The box comes before the shading');
end;

procedure TWordTablesTests.ParagraphShadingAndBorder_Default_WriteNothing;
begin
  FDoc.AddParagraph.AddRun('plain');

  var DocXml := SavedPart('word/document.xml');

  Assert.AreEqual(0, CountOf('<w:shd', DocXml), 'No shading by default');
  Assert.AreEqual(0, CountOf('<w:pBdr>', DocXml), 'No box by default');
end;

procedure TWordTablesTests.ParagraphBorderSpace_IsClamped;
begin
  var Para := FDoc.AddParagraph;
  Para.BorderSpace := 99;

  Assert.AreEqual(31, Para.BorderSpace, 'Word allows at most 31 points');

  Para.BorderSpace := -3;

  Assert.AreEqual(0, Para.BorderSpace, 'Never negative');
end;

procedure TWordTablesTests.Spacing_Set_WritesZeroBeforeAndAfterToo;
begin
  var Para := FDoc.AddParagraph;
  Para.AddRun('tight');
  Para.LineSpacing := TLineSpacing.Create(240, TLineSpacingRule.Auto, 0, 0);

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>', DocXml) > 0,
    'Zero space before and after should be written, so a viewer adds none');
end;

procedure TWordTablesTests.CellRunProperties_AreInSchemaOrder;
begin
  var Cell := FDoc.AddTable(1, 1).Cells[0, 0];
  Cell.Text := 'x';
  Cell.Bold := True;
  Cell.FontSize := 18;
  Cell.FontColor := 'FF0000';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="18"/></w:rPr>', DocXml) > 0,
    'b, color, sz is the schema order');
end;

procedure TWordTablesTests.RunProperties_AreInSchemaOrder;
begin
  var Run := FDoc.AddParagraph.AddRun('link');
  Run.Underline := True;
  Run.FontSize := 20;
  Run.FontColor := '0000FF';

  var DocXml := SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:rPr><w:color w:val="0000FF"/><w:sz w:val="20"/><w:u w:val="single"/></w:rPr>', DocXml) > 0,
    'color, sz, u is the schema order');
end;

procedure TWordTablesTests.Table_NegativeAnchorIndex_IsStillWritten;
begin
  FDoc.AddParagraph.AddRun('Body');
  var Table := FDoc.AddTable(1, 1);
  (Table as TWordTable).AnchorIndex := -1;

  Assert.AreEqual(0, (Table as TWordTable).AnchorIndex, 'Never negative');
  Assert.AreEqual(1, CountOf('<w:tbl>', SavedPart('word/document.xml')));
end;

procedure TWordTablesTests.PageNumberFormat_Translated_IsWritten;
begin
  FDoc.Footer.ShowPageNumber := True;
  FDoc.Footer.PageNumberFormat := 'Seite {page} von {pages}';

  var FooterXml := SavedPart('word/footer1.xml');

  Assert.IsTrue(Pos('>Seite </w:t>', FooterXml) > 0, 'The text before the number');
  Assert.IsTrue(Pos('> von </w:t>', FooterXml) > 0, 'The text between the fields');
  Assert.IsTrue(Pos('w:instr=" PAGE "', FooterXml) < Pos('w:instr=" NUMPAGES "', FooterXml),
    'Number before count, as the format has them');
end;

procedure TWordTablesTests.PageNumberFormat_Translated_RoundTrips;
begin
  FDoc.AddParagraph.AddRun('Body');
  FDoc.Footer.Text := 'Quarterly report';
  FDoc.Footer.ShowPageNumber := True;
  FDoc.Footer.PageNumberFormat := '{pages} & {page}.';
  FDoc.SaveToFile(FTempFile);

  var Doc2 := TWordDocumentFactory.CreateDocument;
  Doc2.LoadFromFile(FTempFile);

  Assert.AreEqual('Quarterly report', Doc2.Footer.Text);
  Assert.IsTrue(Doc2.Footer.ShowPageNumber);
  Assert.AreEqual('{pages} & {page}.', Doc2.Footer.PageNumberFormat);
end;

procedure TWordTablesTests.PageNumberFormat_Empty_RestoresTheDefault;
begin
  FDoc.Footer.PageNumberFormat := 'p. {page}';
  FDoc.Footer.PageNumberFormat := '';

  Assert.AreEqual(DefaultPageNumberFormat, FDoc.Footer.PageNumberFormat);
end;

procedure TWordTablesTests.Table_WithoutColumnWidths_WritesGridColumnPerColumn;
begin
  FDoc.AddTable(2, 3);

  const DocXml = SavedPart('word/document.xml');

  Assert.IsTrue(Pos('</w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>', DocXml) > 0,
    'The grid follows the table properties, with a column for each of the three columns');
end;

procedure TWordTablesTests.Table_FewerColumnWidthsThanColumns_WritesWidthWhereKnown;
begin
  const Table = FDoc.AddTable(1, 2);
  Table.SetColumnWidths([2000]);

  const DocXml = SavedPart('word/document.xml');

  Assert.IsTrue(Pos('<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol/></w:tblGrid>', DocXml) > 0,
    'The first column has its width, the second none');
end;

initialization
  TDUnitX.RegisterTestFixture(TWordTablesTests);

end.
