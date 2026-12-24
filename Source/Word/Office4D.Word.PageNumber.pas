unit Office4D.Word.PageNumber;

interface

type
  /// <summary>
  /// The right-aligned page number line of a header or footer, as XML. Writing
  /// and recognizing it live together: ShowPageNumber is restored only for a
  /// paragraph made of exactly the pieces written here, and a page number made
  /// some other way is read as plain text.
  /// </summary>
  TWordPageNumberParagraph = class
  private
    const
      ParagraphStartXml      = '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>';
      ParagraphEndXml        = '</w:p>';
      TextStartXml           = '<w:r><w:t xml:space="preserve">';
      TextEndXml             = '</w:t></w:r>';
      PageNumberFieldXml     = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
      PageCountFieldXml      = '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
      TokenPatternFormat     = '%s|%s';
      ElementStart           = '<';

    class function BuildTextXml(const Text: string): string; static;
    class function BuildFieldXml(const Token: string): string; static;
    class function CreateTokenPattern: string; static;

    class function TryReadParagraph(const Content: string; const ParagraphStart: Integer; out ParagraphEnd: Integer;
                                    out PageNumberFormat: string; out HasField: Boolean): Boolean; static;
    class function TryReadPiece(const Content: string; const PieceStart: Integer; out PieceEnd: Integer;
                                out PieceFormat: string; out IsField: Boolean): Boolean; static;
    class function TryReadText(const Content: string; const PieceStart: Integer; out PieceEnd: Integer;
                               out Text: string): Boolean; static;
    class function IsAt(const Content, Fragment: string; const Position: Integer): Boolean; static;

  public
    /// <summary>
    /// The paragraph for <c>PageNumberFormat</c>, with a field in place of each
    /// PageNumberToken and PageCountToken.
    /// </summary>
    class function BuildXml(const PageNumberFormat: string): string; static;
    /// <summary>
    /// Finds the paragraph in <c>Content</c>. <c>PageNumberFormat</c> gets its
    /// wording, with the tokens in place of the fields, and <c>RemainingContent</c>
    /// the content without the paragraph.
    /// </summary>
    class function TryExtract(const Content: string; out PageNumberFormat: string; out RemainingContent: string): Boolean; static;
  end;

implementation

uses
  System.SysUtils,
  System.RegularExpressions,
  Office4D.Word,
  Office4D.Xml;

{ TWordPageNumberParagraph }

class function TWordPageNumberParagraph.BuildXml(const PageNumberFormat: string): string;
begin
  Result := ParagraphStartXml;

  const TokenPattern = CreateTokenPattern;
  var TextStart := 1;
  for var Token in TRegEx.Matches(PageNumberFormat, TokenPattern) do
  begin
    const TextBefore = Copy(PageNumberFormat, TextStart, Token.Index - TextStart);
    const TextXml    = BuildTextXml(TextBefore);
    const FieldXml   = BuildFieldXml(Token.Value);

    Result    := Result + TextXml + FieldXml;
    TextStart := Token.Index + Token.Length;
  end;

  const TextAfter    = Copy(PageNumberFormat, TextStart);
  const TextAfterXml = BuildTextXml(TextAfter);
  Result := Result + TextAfterXml + ParagraphEndXml;
end;

class function TWordPageNumberParagraph.BuildTextXml(const Text: string): string;
begin
  Result := '';
  // Spaces alone are text too: they separate the fields.
  if Text.IsEmpty then
    Exit;

  const EscapedText = TXml.Escape(Text);
  Result := TextStartXml + EscapedText + TextEndXml;
end;

class function TWordPageNumberParagraph.BuildFieldXml(const Token: string): string;
begin
  const IsPageCount = (Token = PageCountToken);
  if IsPageCount then
    Result := PageCountFieldXml
  else
    Result := PageNumberFieldXml;
end;

class function TWordPageNumberParagraph.CreateTokenPattern: string;
begin
  const PageNumberPattern = TRegEx.Escape(PageNumberToken);
  const PageCountPattern  = TRegEx.Escape(PageCountToken);

  Result := Format(TokenPatternFormat, [PageNumberPattern, PageCountPattern]);
end;

class function TWordPageNumberParagraph.TryExtract(const Content: string; out PageNumberFormat: string; out RemainingContent: string): Boolean;
begin
  PageNumberFormat := '';
  RemainingContent := Content;

  var ParagraphStart := Pos(ParagraphStartXml, Content);
  while ParagraphStart > 0 do
  begin
    var ParagraphEnd: Integer;
    var HasField: Boolean;
    var ParagraphFormat: string;
    if TryReadParagraph(Content, ParagraphStart, ParagraphEnd, ParagraphFormat, HasField) then
    begin
      // Without a field it is an ordinary right-aligned line.
      Result := HasField;
      if Result then
      begin
        PageNumberFormat := ParagraphFormat;
        RemainingContent := Content.Remove(ParagraphStart - 1, ParagraphEnd - ParagraphStart);
      end;
      Exit;
    end;

    ParagraphStart := Pos(ParagraphStartXml, Content, ParagraphStart + 1);
  end;

  Result := False;
end;

// Reads the paragraph that opens at ParagraphStart: one or more pieces and then
// the end of the paragraph. ParagraphEnd is the position right after it.
class function TWordPageNumberParagraph.TryReadParagraph(const Content: string; const ParagraphStart: Integer;
                                                         out ParagraphEnd: Integer; out PageNumberFormat: string;
                                                         out HasField: Boolean): Boolean;
begin
  ParagraphEnd     := 0;
  PageNumberFormat := '';
  HasField         := False;

  const FormatBuilder = TStringBuilder.Create;
  try
    var Cursor := ParagraphStart + Length(ParagraphStartXml);
    var PieceCount := 0;
    var PieceEnd: Integer;
    var PieceFormat: string;
    var IsField: Boolean;
    while TryReadPiece(Content, Cursor, PieceEnd, PieceFormat, IsField) do
    begin
      FormatBuilder.Append(PieceFormat);
      HasField := (HasField or IsField);
      Cursor   := PieceEnd;
      Inc(PieceCount);
    end;

    const HasPieces = (PieceCount > 0);
    Result := (HasPieces and IsAt(Content, ParagraphEndXml, Cursor));
    if Result then
    begin
      ParagraphEnd     := Cursor + Length(ParagraphEndXml);
      PageNumberFormat := FormatBuilder.ToString;
    end;
  finally
    FormatBuilder.Free;
  end;
end;

class function TWordPageNumberParagraph.TryReadPiece(const Content: string; const PieceStart: Integer; out PieceEnd: Integer;
                                                     out PieceFormat: string; out IsField: Boolean): Boolean;
begin
  PieceEnd    := 0;
  PieceFormat := '';
  IsField     := True;

  if IsAt(Content, PageNumberFieldXml, PieceStart) then
  begin
    PieceEnd    := PieceStart + Length(PageNumberFieldXml);
    PieceFormat := PageNumberToken;
    Exit(True);
  end;

  if IsAt(Content, PageCountFieldXml, PieceStart) then
  begin
    PieceEnd    := PieceStart + Length(PageCountFieldXml);
    PieceFormat := PageCountToken;
    Exit(True);
  end;

  IsField := False;
  Result  := TryReadText(Content, PieceStart, PieceEnd, PieceFormat);
end;

class function TWordPageNumberParagraph.TryReadText(const Content: string; const PieceStart: Integer; out PieceEnd: Integer;
                                                    out Text: string): Boolean;
begin
  PieceEnd := 0;
  Text     := '';

  if not IsAt(Content, TextStartXml, PieceStart) then
    Exit(False);

  const TextStart = PieceStart + Length(TextStartXml);
  const TextEnd   = Pos(ElementStart, Content, TextStart);
  Result := ((TextEnd > 0) and IsAt(Content, TextEndXml, TextEnd));
  if not Result then
    Exit;

  const EscapedText = Copy(Content, TextStart, TextEnd - TextStart);
  Text     := TXml.Unescape(EscapedText);
  PieceEnd := TextEnd + Length(TextEndXml);
end;

class function TWordPageNumberParagraph.IsAt(const Content, Fragment: string; const Position: Integer): Boolean;
begin
  const Found = Copy(Content, Position, Length(Fragment));
  Result := (Found = Fragment);
end;

end.
