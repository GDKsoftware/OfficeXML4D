unit Office4D.Word.PageNumber;

interface

uses
  System.RegularExpressions;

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
      TextGroup              = 1;
      TokenPatternFormat     = '%s|%s';
      PiecePatternFormat     = '%s([^<]*)%s|%s|%s';
      ParagraphPatternFormat = '%s(?:%s)+%s';

    class function BuildTextXml(const Text: string): string; static;
    class function BuildFieldXml(const Token: string): string; static;
    class function CreateTokenPattern: string; static;

    class function CreatePiecePattern: string; static;
    class function CreateParagraphPattern: string; static;
    class function ReadFormat(const ParagraphXml: string): string; static;
    class function ReadPiece(const Piece: TMatch): string; static;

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

  const ParagraphPattern = CreateParagraphPattern;
  const Paragraph        = TRegEx.Match(Content, ParagraphPattern);
  Result := Paragraph.Success;
  if not Result then
    Exit;

  // Without a field it is an ordinary right-aligned line.
  const HasField = (Paragraph.Value.Contains(PageNumberFieldXml) or
                    Paragraph.Value.Contains(PageCountFieldXml));
  Result := HasField;
  if not Result then
    Exit;

  PageNumberFormat := ReadFormat(Paragraph.Value);
  RemainingContent := Content.Remove(Paragraph.Index - 1, Paragraph.Length);
end;

class function TWordPageNumberParagraph.CreateParagraphPattern: string;
begin
  const StartPattern = TRegEx.Escape(ParagraphStartXml);
  const PiecePattern = CreatePiecePattern;
  const EndPattern   = TRegEx.Escape(ParagraphEndXml);

  Result := Format(ParagraphPatternFormat, [StartPattern, PiecePattern, EndPattern]);
end;

class function TWordPageNumberParagraph.CreatePiecePattern: string;
begin
  const TextStartPattern  = TRegEx.Escape(TextStartXml);
  const TextEndPattern    = TRegEx.Escape(TextEndXml);
  const PageNumberPattern = TRegEx.Escape(PageNumberFieldXml);
  const PageCountPattern  = TRegEx.Escape(PageCountFieldXml);

  Result := Format(PiecePatternFormat, [TextStartPattern, TextEndPattern, PageNumberPattern, PageCountPattern]);
end;

class function TWordPageNumberParagraph.ReadFormat(const ParagraphXml: string): string;
begin
  Result := '';

  const PiecePattern = CreatePiecePattern;
  for var Piece in TRegEx.Matches(ParagraphXml, PiecePattern) do
  begin
    const PieceFormat = ReadPiece(Piece);
    Result := Result + PieceFormat;
  end;
end;

class function TWordPageNumberParagraph.ReadPiece(const Piece: TMatch): string;
begin
  const IsPageNumber = (Piece.Value = PageNumberFieldXml);
  const IsPageCount  = (Piece.Value = PageCountFieldXml);

  if IsPageNumber then
  begin
    Result := PageNumberToken;
    Exit;
  end;

  if IsPageCount then
  begin
    Result := PageCountToken;
    Exit;
  end;

  const EscapedText = Piece.Groups[TextGroup].Value;
  Result := TXml.Unescape(EscapedText);
end;

end.
