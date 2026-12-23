unit Office4D.Word.RunTokens;

interface

type
  {$SCOPEDENUMS ON}
  TWordRunTokenKind = (Text, LineBreak, Tab, Picture);
  {$SCOPEDENUMS OFF}

  TWordRunToken = record
    Kind: TWordRunTokenKind;

    /// 1-based position of the '&lt;' the token starts at.
    Position: Integer;

    /// The content of a Text token as it stands in the XML, still escaped.
    EscapedText: string;
  end;

  /// The next occurrence of one character, remembered between searches so that
  /// a series of searches that moves forward reads every character once.
  TWordRunCharacterSearch = record
  private
    FCharacter: Char;
    FSearchedFrom: Integer;
    FFoundAt: Integer;

  public
    class function Create(const Character: Char): TWordRunCharacterSearch; static;

    /// The position of the first occurrence at or after From, or 0 without one.
    function Find(const Xml: string; const From: Integer): Integer;
  end;

  /// <summary>
  /// Reads the content of a run in document order: every w:t that holds only
  /// text, every w:br and w:tab, and the start of every w:drawing and w:pict.
  /// Other elements are passed over, and so is the content of a picture apart
  /// from the tokens in it. Reading takes time in proportion to the length of
  /// the XML, whatever the XML holds.
  /// </summary>
  TWordRunTokenizer = class
  private
    const
      ElementStart     = '<';
      TagEnd           = '>';
      EmptyElementMark = '/';
      TextOpenName     = '<w:t';
      TextCloseTag     = '</w:t>';
      BreakOpenName    = '<w:br';
      TabOpenName      = '<w:tab';
      DrawingOpenName  = '<w:drawing';
      PictureOpenName  = '<w:pict';

    var
      FXml: string;
      FCursor: Integer;
      FElementStarts: TWordRunCharacterSearch;
      FTagEnds: TWordRunCharacterSearch;
      FTextEnds: TWordRunCharacterSearch;

    function TryReadTokenAt(const Start: Integer; out Token: TWordRunToken): Boolean;
    function TryReadText(const Start: Integer; out EscapedText: string; out TokenEnd: Integer): Boolean;
    function TryReadEmptyElement(const OpenName: string; const Start: Integer; out TokenEnd: Integer): Boolean;
    function TryReadPictureStart(const OpenName: string; const Start: Integer; out TokenEnd: Integer): Boolean;
    function IsAt(const Fragment: string; const Position: Integer): Boolean;
    function IsWhitespaceAt(const Position: Integer): Boolean;

  public
    constructor Create(const Xml: string);

    /// False when the XML holds no further token.
    function TryReadNext(out Token: TWordRunToken): Boolean;
  end;

implementation

uses
  System.SysUtils;

{ TWordRunCharacterSearch }

class function TWordRunCharacterSearch.Create(const Character: Char): TWordRunCharacterSearch;
begin
  Result.FCharacter    := Character;
  Result.FSearchedFrom := 0;
  Result.FFoundAt      := 0;
end;

function TWordRunCharacterSearch.Find(const Xml: string; const From: Integer): Integer;
begin
  const HasSearched   = (FSearchedFrom > 0);
  const IsAfterSearch = (From >= FSearchedFrom);
  const IsBeforeFound = ((FFoundAt = 0) or (From <= FFoundAt));
  const IsRemembered  = (HasSearched and IsAfterSearch and IsBeforeFound);
  if not IsRemembered then
  begin
    FSearchedFrom := From;
    FFoundAt      := Pos(FCharacter, Xml, From);
  end;

  Result := FFoundAt;
end;

{ TWordRunTokenizer }

constructor TWordRunTokenizer.Create(const Xml: string);
begin
  inherited Create;

  FXml           := Xml;
  FCursor        := 1;
  FElementStarts := TWordRunCharacterSearch.Create(ElementStart);
  FTagEnds       := TWordRunCharacterSearch.Create(TagEnd);
  FTextEnds      := TWordRunCharacterSearch.Create(ElementStart);
end;

function TWordRunTokenizer.TryReadNext(out Token: TWordRunToken): Boolean;
begin
  while True do
  begin
    const Start = FElementStarts.Find(FXml, FCursor);
    const HasElement = (Start > 0);
    if not HasElement then
      Exit(False);

    // Every token a reader can use holds the end of a tag, so without one
    // ahead there is nothing left to read.
    const NextTagEnd = FTagEnds.Find(FXml, Start);
    const HasTagEnd  = (NextTagEnd > 0);
    if not HasTagEnd then
      Exit(False);

    FCursor := Start + 1;
    if TryReadTokenAt(Start, Token) then
      Exit(True);
  end;
end;

function TWordRunTokenizer.TryReadTokenAt(const Start: Integer; out Token: TWordRunToken): Boolean;
begin
  Token.Position    := Start;
  Token.EscapedText := '';

  var TokenEnd: Integer;
  if TryReadText(Start, Token.EscapedText, TokenEnd) then
    Token.Kind := TWordRunTokenKind.Text
  else if TryReadEmptyElement(BreakOpenName, Start, TokenEnd) then
    Token.Kind := TWordRunTokenKind.LineBreak
  else if TryReadEmptyElement(TabOpenName, Start, TokenEnd) then
    Token.Kind := TWordRunTokenKind.Tab
  else if TryReadPictureStart(DrawingOpenName, Start, TokenEnd) or TryReadPictureStart(PictureOpenName, Start, TokenEnd) then
    Token.Kind := TWordRunTokenKind.Picture
  else
    Exit(False);

  FCursor := TokenEnd;
  Result  := True;
end;

// A w:t counts when its content runs up to its own closing tag without another
// element in between.
function TWordRunTokenizer.TryReadText(const Start: Integer; out EscapedText: string; out TokenEnd: Integer): Boolean;
begin
  EscapedText := '';
  TokenEnd    := 0;

  if not IsAt(TextOpenName, Start) then
    Exit(False);

  const NameEnd = Start + Length(TextOpenName);
  var OpenTagEnd := 0;
  if IsAt(TagEnd, NameEnd) then
    OpenTagEnd := NameEnd
  else if IsWhitespaceAt(NameEnd) then
    OpenTagEnd := FTagEnds.Find(FXml, NameEnd + 1);

  const HasOpenTag = (OpenTagEnd > 0);
  if not HasOpenTag then
    Exit(False);

  const TextStart = OpenTagEnd + 1;
  const TextEnd   = FTextEnds.Find(FXml, TextStart);
  const IsClosed  = ((TextEnd > 0) and IsAt(TextCloseTag, TextEnd));
  if not IsClosed then
    Exit(False);

  EscapedText := Copy(FXml, TextStart, TextEnd - TextStart);
  TokenEnd    := TextEnd + Length(TextCloseTag);
  Result      := True;
end;

// The tag of a w:br or w:tab, with or without attributes and written as an
// empty element or as a start tag.
function TWordRunTokenizer.TryReadEmptyElement(const OpenName: string; const Start: Integer; out TokenEnd: Integer): Boolean;
begin
  TokenEnd := 0;

  if not IsAt(OpenName, Start) then
    Exit(False);

  const NameEnd = Start + Length(OpenName);
  var OpenTagEnd := 0;
  if IsAt(TagEnd, NameEnd) then
    OpenTagEnd := NameEnd
  else if IsAt(EmptyElementMark + TagEnd, NameEnd) then
    OpenTagEnd := NameEnd + 1
  else if IsWhitespaceAt(NameEnd) then
    OpenTagEnd := FTagEnds.Find(FXml, NameEnd + 1);

  Result := (OpenTagEnd > 0);
  if Result then
    TokenEnd := OpenTagEnd + 1;
end;

function TWordRunTokenizer.TryReadPictureStart(const OpenName: string; const Start: Integer; out TokenEnd: Integer): Boolean;
begin
  const NameEnd = Start + Length(OpenName);
  Result   := (IsAt(OpenName, Start) and (IsAt(TagEnd, NameEnd) or IsWhitespaceAt(NameEnd)));
  TokenEnd := NameEnd + 1;
end;

function TWordRunTokenizer.IsAt(const Fragment: string; const Position: Integer): Boolean;
begin
  const FragmentLength = Length(Fragment);
  const FitsInXml      = (Position + FragmentLength - 1 <= Length(FXml));
  Result := (FitsInXml and (StrLComp(PChar(FXml) + Position - 1, PChar(Fragment), FragmentLength) = 0));
end;

function TWordRunTokenizer.IsWhitespaceAt(const Position: Integer): Boolean;
begin
  const IsInXml = (Position <= Length(FXml));
  Result := (IsInXml and CharInSet(FXml[Position], [' ', #9, #10, #11, #12, #13]));
end;

end.
