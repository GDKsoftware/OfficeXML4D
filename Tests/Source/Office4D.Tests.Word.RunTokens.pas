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
  TWordRunTokenizerTests = class
  private
    function ReadTokens(const Xml: string): string;
    function DescribeToken(const Token: TWordRunToken): string;

  public
    [Test]
    [TestCase('PlainText', '<w:t>abc</w:t>|T:abc', '|')]
    [TestCase('TextWithAttribute', '<w:t xml:space="preserve">a b</w:t>|T:a b', '|')]
    [TestCase('EmptyText', '<w:t></w:t>|T:', '|')]
    [TestCase('EmptyTextElement', '<w:t/>|none', '|')]
    [TestCase('EscapedText', '<w:t>a &amp; b</w:t>|T:a &amp; b', '|')]
    [TestCase('TextBreakText', '<w:t>a</w:t><w:br/><w:t>b</w:t>|T:a,B,T:b', '|')]
    [TestCase('BreakWithAttribute', '<w:br w:type="page"/>|B', '|')]
    [TestCase('BreakAsStartTag', '<w:br></w:br>|B', '|')]
    [TestCase('Tab', '<w:t>a</w:t><w:tab/><w:t>b</w:t>|T:a,TAB,T:b', '|')]
    [TestCase('TabStopDefinition', '<w:tabs><w:tab w:val="left"/></w:tabs>|TAB', '|')]
    [TestCase('RunProperties', '<w:rPr><w:b/><w:tblPr/></w:rPr><w:t>a</w:t>|T:a', '|')]
    [TestCase('Drawing', '<w:drawing><a:blip r:embed="rId1"/></w:drawing>|P', '|')]
    [TestCase('VmlPicture', '<w:pict ><v:imagedata r:id="rId1"/></w:pict>|P', '|')]
    [TestCase('TextInsideDrawing', '<w:drawing><w:t>in</w:t></w:drawing><w:t>out</w:t>|P,T:in,T:out', '|')]
    [TestCase('TextWithChildElement', '<w:t>a<w:b/>b</w:t>|none', '|')]
    [TestCase('TextNeverClosed', '<w:t>abc|none', '|')]
    [TestCase('NoElements', 'abc|none', '|')]
    procedure TryReadNext_RunXml_ReadsTokensInOrder(const Xml, ExpectedTokens: string);

    [Test]
    procedure TryReadNext_Token_StatesWhereItStarts;

    [Test]
    procedure TryReadNext_ManyUnfinishedTextElements_ReadsNoToken;

    [Test]
    procedure TryReadNext_ManyUnclosedTextElements_ReadsNoToken;

    [Test]
    procedure TryReadNext_ManyTextElements_ReadsEach;
  end;

  /// <summary>
  /// The tokenizer against the regular expression it replaced, on the XML of
  /// the sample documents.
  /// </summary>
  [TestFixture]
  TWordRunTokenCorpusTests = class(TOffice4DTests)
  private
    function ReadTokens(const Xml: string): string;
    function ReadReferenceTokens(const Xml: string): string;

  public
    [Test]
    procedure TryReadNext_PartsOfSampleDocument_MatchReference;

    [Test]
    [TestCase('TextBreakTab', '<w:r><w:t>a</w:t><w:br/><w:tab/><w:t xml:space="preserve"> b</w:t></w:r>')]
    [TestCase('PageBreak', '<w:r><w:br w:type="page"/><w:t>next</w:t></w:r>')]
    [TestCase('EmptyTextElements', '<w:r><w:t/><w:t /><w:t></w:t></w:r>')]
    [TestCase('DrawingWithTextBox', '<w:r><w:drawing><wp:inline><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></wp:inline></w:drawing></w:r>')]
    [TestCase('VmlPicture', '<w:r><w:pict><v:shape><v:imagedata r:id="rId4"/></v:shape></w:pict></w:r>')]
    [TestCase('TabStops', '<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:tab/><w:t>a</w:t></w:r>')]
    [TestCase('TextWithChildElement', '<w:r><w:t>a<w:b/>b</w:t><w:t>c</w:t></w:r>')]
    [TestCase('SimilarNames', '<w:r><w:tbl/><w:tc/><w:tr/><w:br/><w:bookmarkStart/><w:t>a</w:t></w:r>')]
    procedure TryReadNext_RunXml_MatchesReference(const Xml: string);
  end;

implementation

uses
  System.Classes,
  System.Zip,
  System.RegularExpressions;

const
  TokenSeparator      = ',';
  NoTokens            = 'none';
  TextTokenFormat     = 'T:%s';
  LineBreakToken      = 'B';
  TabToken            = 'TAB';
  PictureToken        = 'P';
  PositionedFormat    = '%d=%s';
  UnknownKindMessage  = 'Unsupported run token: %d';

  ManyElements        = 200000;
  UnfinishedTextStart = '<w:t ';
  UnclosedTextElement = '<w:t>a';

  WordPartPrefix      = 'word/';
  XmlPartSuffix       = '.xml';

  // The expressions the Word reader used for run content.
  ReferenceTextPattern = '<w:t(?:\s[^>]*)?>([^<]*)</w:t>';
  ReferencePattern     = ReferenceTextPattern + '|<w:t\s*/>|<w:br(?:\s[^>]*)?/?>|<w:tab(?:\s[^>]*)?/?>' +
                         '|<w:drawing[\s>]|<w:pict[\s>]';
  ReferenceTextStart   = '<w:t';
  ReferenceTextEnd     = '</w:t>';
  ReferenceBreakStart  = '<w:br';
  ReferenceTabStart    = '<w:tab';
  ReferenceDrawing     = '<w:drawing';
  ReferencePicture     = '<w:pict';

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

procedure TWordRunTokenizerTests.TryReadNext_ManyUnfinishedTextElements_ReadsNoToken;
begin
  const Xml = DupeString(UnfinishedTextStart, ManyElements);

  const Tokens = ReadTokens(Xml);

  Assert.AreEqual(NoTokens, Tokens);
end;

procedure TWordRunTokenizerTests.TryReadNext_ManyUnclosedTextElements_ReadsNoToken;
begin
  const Xml = DupeString(UnfinishedTextStart, ManyElements) + DupeString(UnclosedTextElement, ManyElements);

  const Tokens = ReadTokens(Xml);

  Assert.AreEqual(NoTokens, Tokens);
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

{ TWordRunTokenCorpusTests }

function TWordRunTokenCorpusTests.ReadTokens(const Xml: string): string;
begin
  const Tokens    = TStringList.Create;
  const Tokenizer = TWordRunTokenizer.Create(Xml);
  try
    var Token: TWordRunToken;
    while Tokenizer.TryReadNext(Token) do
    begin
      var Described := '';
      case Token.Kind of
        TWordRunTokenKind.Text      : Described := Format(TextTokenFormat, [Token.EscapedText]);
        TWordRunTokenKind.LineBreak : Described := LineBreakToken;
        TWordRunTokenKind.Tab       : Described := TabToken;
        TWordRunTokenKind.Picture   : Described := PictureToken;
      else
        raise ENotSupportedException.CreateFmt(UnknownKindMessage, [Ord(Token.Kind)]);
      end;

      Tokens.Add(Format(PositionedFormat, [Token.Position, Described]));
    end;

    Result := Tokens.Text;
  finally
    Tokenizer.Free;
    Tokens.Free;
  end;
end;

// What the reader did with each match of the expression: a match of an empty
// w:t element led to nothing.
function TWordRunTokenCorpusTests.ReadReferenceTokens(const Xml: string): string;
begin
  const Tokens = TStringList.Create;
  try
    for var Match in TRegEx.Matches(Xml, ReferencePattern) do
    begin
      const Matched = Match.Value;

      var Described := '';
      if Matched.StartsWith(ReferenceBreakStart) then
        Described := LineBreakToken
      else if Matched.StartsWith(ReferenceTabStart) then
        Described := TabToken
      else if Matched.StartsWith(ReferenceDrawing) or Matched.StartsWith(ReferencePicture) then
        Described := PictureToken
      else if Matched.StartsWith(ReferenceTextStart) and Matched.EndsWith(ReferenceTextEnd) then
        Described := Format(TextTokenFormat, [Match.Groups[1].Value]);

      const LedToSomething = (Described <> '');
      if LedToSomething then
        Tokens.Add(Format(PositionedFormat, [Match.Index, Described]));
    end;

    Result := Tokens.Text;
  finally
    Tokens.Free;
  end;
end;

procedure TWordRunTokenCorpusTests.TryReadNext_PartsOfSampleDocument_MatchReference;
begin
  var ComparedParts := 0;

  const Zip = TZipFile.Create;
  try
    Zip.Open(GetWordSamplePath, zmRead);
    for var PartName in Zip.FileNames do
    begin
      const IsWordXml = (PartName.StartsWith(WordPartPrefix) and PartName.EndsWith(XmlPartSuffix));
      if not IsWordXml then
        Continue;

      var PartBytes: TBytes;
      Zip.Read(PartName, PartBytes);
      const Xml = TEncoding.UTF8.GetString(PartBytes);

      Assert.AreEqual(ReadReferenceTokens(Xml), ReadTokens(Xml), PartName);
      Inc(ComparedParts);
    end;
  finally
    Zip.Free;
  end;

  Assert.IsTrue(ComparedParts > 0, 'The sample document holds XML parts');
end;

procedure TWordRunTokenCorpusTests.TryReadNext_RunXml_MatchesReference(const Xml: string);
begin
  const ReferenceTokens = ReadReferenceTokens(Xml);

  const Tokens = ReadTokens(Xml);

  Assert.AreEqual(ReferenceTokens, Tokens);
end;

end.
