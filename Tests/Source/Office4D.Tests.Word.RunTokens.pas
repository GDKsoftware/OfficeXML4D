unit Office4D.Tests.Word.RunTokens;

interface

uses
  System.SysUtils,
  System.StrUtils,
  DUnitX.TestFramework,
  Office4D.Tests.Samples,
  Office4D.Word.RunTokens;

type
  /// <summary>
  /// What TWordRunTokenizer reads from run XML. ExpectedTokens lists the
  /// tokens as kind and text, separated by a comma: T:text, B, TAB and P, or
  /// none when there is no token.
  /// </summary>
  [TestFixture]
  TWordRunTokenizerTests = class(TOffice4DTests)
  private
    function ReadTokens(const Xml: string): string;
    function DescribeToken(const Token: TWordRunToken): string;
    function ReadSamplePart(const PartName: string): string;

  public
    [Test]
    [TestCase('PlainText', '<w:t>abc</w:t>|T:abc', '|')]
    [TestCase('TextWithAttribute', '<w:t xml:space="preserve">a b</w:t>|T:a b', '|')]
    [TestCase('EmptyText', '<w:t></w:t>|T:', '|')]
    [TestCase('EmptyTextElement', '<w:t/>|none', '|')]
    [TestCase('EmptyTextElementWithSpace', '<w:t />|none', '|')]
    [TestCase('EscapedText', '<w:t>a &amp; b</w:t>|T:a &amp; b', '|')]
    [TestCase('TextBreakText', '<w:t>a</w:t><w:br/><w:t>b</w:t>|T:a,B,T:b', '|')]
    [TestCase('BreakWithAttribute', '<w:br w:type="page"/><w:t>next</w:t>|B,T:next', '|')]
    [TestCase('BreakAsStartTag', '<w:br></w:br>|B', '|')]
    [TestCase('Tab', '<w:t>a</w:t><w:tab/><w:t>b</w:t>|T:a,TAB,T:b', '|')]
    [TestCase('TabStopDefinition', '<w:tabs><w:tab w:val="left"/></w:tabs>|TAB', '|')]
    [TestCase('RunProperties', '<w:rPr><w:b/><w:tblPr/></w:rPr><w:t>a</w:t>|T:a', '|')]
    [TestCase('SimilarNames', '<w:tbl/><w:tc/><w:tr/><w:bookmarkStart/><w:t>a</w:t>|T:a', '|')]
    [TestCase('Drawing', '<w:drawing><a:blip r:embed="rId1"/></w:drawing>|P', '|')]
    [TestCase('VmlPicture', '<w:pict ><v:imagedata r:id="rId1"/></w:pict>|P', '|')]
    [TestCase('TextInsideDrawing', '<w:drawing><w:t>in</w:t></w:drawing><w:t>out</w:t>|P,T:in,T:out', '|')]
    [TestCase('TextWithChildElement', '<w:t>a<w:b/>b</w:t><w:t>c</w:t>|T:c', '|')]
    [TestCase('TextNeverClosed', '<w:t>abc|none', '|')]
    [TestCase('TagNeverClosed', '<w:t <w:t a|none', '|')]
    [TestCase('NoElements', 'abc|none', '|')]
    procedure TryReadNext_RunXml_ReadsTokensInOrder(const Xml, ExpectedTokens: string);

    [Test]
    procedure TryReadNext_Token_StatesWhereItStarts;

    [Test]
    procedure TryReadNext_ManyTextElements_ReadsEach;

    [Test]
    procedure TryReadNext_BodyOfSampleDocument_ReadsItsText;
  end;

implementation

uses
  System.Classes,
  System.Zip;

const
  TokenSeparator      = ',';
  NoTokens            = 'none';
  TextTokenFormat     = 'T:%s';
  LineBreakToken      = 'B';
  TabToken            = 'TAB';
  PictureToken        = 'P';
  UnknownKindMessage  = 'Unsupported run token: %d';

  ManyElements        = 200000;
  SampleBodyPart      = 'word/document.xml';

  // The runs of Tests\Samples\Word\simple_word.docx, in document order.
  SampleBodyTokens    = 'T:Hello,T: World';

{ TWordRunTokenizerTests }

function TWordRunTokenizerTests.ReadTokens(const Xml: string): string;
begin
  const Tokens    = TStringList.Create;
  const Tokenizer = TWordRunTokenizer.Create(Xml);
  try
    Tokens.Delimiter       := TokenSeparator;
    Tokens.StrictDelimiter := True;
    Tokens.QuoteChar       := #0;

    var Token: TWordRunToken;
    while Tokenizer.TryReadNext(Token) do
    begin
      Tokens.Add(DescribeToken(Token));
    end;

    const HasTokens = (Tokens.Count > 0);
    if HasTokens then
      Result := Tokens.DelimitedText
    else
      Result := NoTokens;
  finally
    Tokenizer.Free;
    Tokens.Free;
  end;
end;

function TWordRunTokenizerTests.DescribeToken(const Token: TWordRunToken): string;
begin
  case Token.Kind of
    TWordRunTokenKind.Text      : Result := Format(TextTokenFormat, [Token.EscapedText]);
    TWordRunTokenKind.LineBreak : Result := LineBreakToken;
    TWordRunTokenKind.Tab       : Result := TabToken;
    TWordRunTokenKind.Picture   : Result := PictureToken;
  else
    raise ENotSupportedException.CreateFmt(UnknownKindMessage, [Ord(Token.Kind)]);
  end;
end;

function TWordRunTokenizerTests.ReadSamplePart(const PartName: string): string;
begin
  const Zip = TZipFile.Create;
  try
    Zip.Open(GetWordSamplePath, zmRead);

    var PartBytes: TBytes;
    Zip.Read(PartName, PartBytes);
    Result := TEncoding.UTF8.GetString(PartBytes);
  finally
    Zip.Free;
  end;
end;

procedure TWordRunTokenizerTests.TryReadNext_RunXml_ReadsTokensInOrder(const Xml, ExpectedTokens: string);
begin
  const Tokens = ReadTokens(Xml);

  Assert.AreEqual(ExpectedTokens, Tokens);
end;

procedure TWordRunTokenizerTests.TryReadNext_Token_StatesWhereItStarts;
begin
  const Xml             = '<w:rPr/><w:drawing>';
  const DrawingPosition = 9;

  const Tokenizer = TWordRunTokenizer.Create(Xml);
  try
    var Token: TWordRunToken;
    const HasToken = Tokenizer.TryReadNext(Token);

    Assert.IsTrue(HasToken);
    Assert.AreEqual(DrawingPosition, Token.Position);
  finally
    Tokenizer.Free;
  end;
end;

procedure TWordRunTokenizerTests.TryReadNext_ManyTextElements_ReadsEach;
begin
  const Xml = DupeString('<w:t>a</w:t>', ManyElements);

  const Tokenizer = TWordRunTokenizer.Create(Xml);
  try
    var TokenCount := 0;
    var Token: TWordRunToken;
    while Tokenizer.TryReadNext(Token) do
    begin
      Inc(TokenCount);
    end;

    Assert.AreEqual(ManyElements, TokenCount);
  finally
    Tokenizer.Free;
  end;
end;

procedure TWordRunTokenizerTests.TryReadNext_BodyOfSampleDocument_ReadsItsText;
begin
  const Xml = ReadSamplePart(SampleBodyPart);

  const Tokens = ReadTokens(Xml);

  Assert.AreEqual(SampleBodyTokens, Tokens);
end;

end.
