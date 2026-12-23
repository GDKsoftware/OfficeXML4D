unit Office4D.Xml;

interface

uses
  System.SysUtils;

type
  /// <summary>
  /// One element located by <see cref="TXml.FindElements"/>. Positions are
  /// 1-based indexes into the scanned XML: StartPos points at the '&lt;' of the
  /// opening tag, EndPos at the first character after the closing tag.
  /// </summary>
  TXmlElement = record
  public
    StartPos: Integer;
    EndPos: Integer;
    OpenTag: string;
    Inner: string;

    /// <summary>
    /// The value of the attribute Name on this element, see
    /// <see cref="TXml.AttributeValue"/>.
    /// </summary>
    function Attribute(const Name: string): string;
  end;

  /// <summary>
  /// Shared XML text helpers used by the Word, Excel and PowerPoint modules.
  /// Escape is applied when writing element/attribute text, Unescape when
  /// reading it back, so text round-trips through the five predefined entities.
  /// Escape leaves out what XML 1.0 cannot carry at all: control characters
  /// other than tab, line feed and carriage return, and unpaired surrogates.
  /// </summary>
  TXml = record
  private
    class function ScanTagEnd(const Xml: string; TagStart: Integer): Integer; static;
    class function IsTagNameEnd(const Value: Char): Boolean; static;
    class function CloseTagEnd(const Xml, ClosePrefix: string; const Cursor: Integer): Integer; static;
    class function SelectAlternateContentBranch(const AlternateContentXml: string): string; static;
    class function ReduceAlternateContentLevel(const Xml: string; const MaxNestingDepth, Depth: Integer): string; static;
    class function IsWrittenUnchanged(const Value: string; const Index: Integer): Boolean; static;
    class function IsSurrogatePairAt(const Value: string; const Index: Integer): Boolean; static;
    class procedure AppendEscaped(const Builder: TStringBuilder; const Character: Char); static;
    class function TryDecodeReference(const Value: string; const Start: Integer; out Decoded: string;
                                      out ReferenceEnd: Integer): Boolean; static;
    class function TryDecodeEntity(const Name: string; out Decoded: string): Boolean; static;
    class function TryDecodeCharacterReference(const Name: string; out Decoded: string): Boolean; static;
    class function TryParseCodePoint(const Digits: string; const Base: Integer; out CodePoint: Integer): Boolean; static;
    class function DigitValueOf(const Digit: Char): Integer; static;
    class function IsXmlCharacter(const CodePoint: Integer): Boolean; static;
  public
    class function Escape(const Value: string): string; static;
    class function Unescape(const Value: string): string; static;

    /// <summary>
    /// Returns the value of the attribute Name in StartTag with its entities
    /// decoded, or an empty string when the tag has no such attribute. The
    /// order of the attributes, the quote character and whitespace around '='
    /// make no difference. Name is matched as written, prefix included.
    /// </summary>
    class function AttributeValue(const StartTag, Name: string): string; static;

    /// <summary>
    /// Returns True and the decoded value when StartTag carries the attribute
    /// Name, so an attribute that is present but empty can be told apart from
    /// one that is missing.
    /// </summary>
    class function TryGetAttribute(const StartTag, Name: string; out Value: string): Boolean; static;

    /// <summary>
    /// Returns the prefix, colon included, that Xml binds to NamespaceUri, or
    /// an empty string when NamespaceUri is the default namespace or is not
    /// declared. Writers are free to choose a prefix, so a reader prepends this
    /// to the local names it looks for.
    /// </summary>
    class function PrefixOf(const Xml, NamespaceUri: string): string; static;

    /// <summary>
    /// Reads an xsd:boolean: '1' and 'true' are True, '0' and 'false' are
    /// False, and anything else, an absent attribute included, is Default.
    /// </summary>
    class function BooleanOf(const Value: string; const Default: Boolean): Boolean; static;

    /// <summary>
    /// Returns True and the first ElementName element of Xml, as
    /// <see cref="FindElements"/> would list it first.
    /// </summary>
    class function TryFindElement(const Xml, ElementName: string; out Element: TXmlElement): Boolean; static;

    /// <summary>
    /// Returns every ElementName element at the outermost nesting level of Xml,
    /// in document order. Elements of the same name nested inside a result are
    /// part of its Inner and are never returned separately, which lets callers
    /// deal with constructs such as a w:p inside a text box explicitly.
    /// Matching is exact and delimiter-aware, so scanning for 'w:r' never hits
    /// 'w:rPr'. Self-closing elements are returned with an empty Inner.
    /// </summary>
    class function FindElements(const Xml, ElementName: string): TArray<TXmlElement>; static;

    /// <summary>
    /// Returns Xml with each of the given elements, opening and closing tag
    /// included, replaced by what GetReplacement yields for it. A nil
    /// GetReplacement drops the elements. The elements must belong to Xml and
    /// be ordered by StartPos, which is what FindElements returns.
    /// </summary>
    class function ReplaceElements(const Xml: string; const Elements: TArray<TXmlElement>;
      const GetReplacement: TFunc<TXmlElement, string>): string; static;

    /// <summary>
    /// Returns Xml with the given elements cut out, opening and closing tag
    /// included.
    /// </summary>
    class function RemoveElements(const Xml: string; const Elements: TArray<TXmlElement>): string; static;

    /// <summary>
    /// Replaces every mc:AlternateContent element by the branch a consumer is
    /// meant to read: the first mc:Choice, or mc:Fallback when no choice is
    /// offered. Both branches describe the same content, so reading them both
    /// yields every shape and its text twice. A branch that holds
    /// mc:AlternateContent elements of its own is reduced the same way, at
    /// most MaxNestingDepth levels deep; deeper nesting raises ENestingTooDeep.
    /// </summary>
    class function ReduceAlternateContent(const Xml: string; const MaxNestingDepth: Integer): string; overload; static;

    /// <summary>
    /// ReduceAlternateContent with TPackageReadLimits.DefaultMaxNestingDepth.
    /// </summary>
    class function ReduceAlternateContent(const Xml: string): string; overload; static;
  end;

implementation

uses
  System.Character,
  System.Generics.Collections,
  System.RegularExpressions,
  System.StrUtils,
  Office4D.Errors,
  Office4D.Package.ReadLimits;

type
  /// <summary>
  /// Walks the attributes of one start tag in document order, so a value that
  /// happens to contain name="..." text is never mistaken for an attribute.
  /// </summary>
  TAttributeScanner = record
  private
    FTag: string;
    FCursor: Integer;

    function IsAtEnd: Boolean;
    function IsWhitespace: Boolean;
    procedure SkipWhitespace;
    function ReadName: string;
    function TryReadQuotedValue(out RawValue: string): Boolean;
  public
    constructor Create(const StartTag: string);

    function TryReadNext(out Name, RawValue: string): Boolean;
  end;

const
  ElementAlternateContent = 'mc:AlternateContent';
  ElementChoice = 'mc:Choice';
  ElementFallback = 'mc:Fallback';

  ReferenceStart             = '&';
  ReferenceTerminator        = ';';
  CharacterReferenceMarker   = '#';
  HexadecimalReferenceMarker = '#x';
  CharacterMarkerLength      = Length(CharacterReferenceMarker);
  HexadecimalMarkerLength    = Length(HexadecimalReferenceMarker);
  MaxReferenceNameLength     = 32;
  DecimalBase                = 10;
  HexadecimalBase            = 16;
  FirstLetterDigitValue      = 10;
  NoDigit                    = -1;
  MaxCodePoint               = $10FFFF;

  PredefinedEntityNames:      array[0..4] of string = ('lt', 'gt', 'quot', 'apos', 'amp');
  PredefinedEntityCharacters: array[0..4] of Char   = ('<', '>', '"', '''', '&');

  SurrogatePairLength = 2;

  AlternateContentTooDeepMessage = 'mc:AlternateContent is nested more than %d levels deep';

{ TAttributeScanner }

constructor TAttributeScanner.Create(const StartTag: string);
begin
  FTag := StartTag;
  FCursor := 2;

  while not IsAtEnd and not IsWhitespace and not CharInSet(FTag[FCursor], ['/', '>']) do
    Inc(FCursor);
end;

function TAttributeScanner.TryReadNext(out Name, RawValue: string): Boolean;
begin
  SkipWhitespace;
  Name := ReadName;
  if Name.IsEmpty then
    Exit(False);

  SkipWhitespace;
  const HasEqualsSign = (not IsAtEnd and (FTag[FCursor] = '='));
  if not HasEqualsSign then
    Exit(False);

  Inc(FCursor);
  SkipWhitespace;
  Result := TryReadQuotedValue(RawValue);
end;

function TAttributeScanner.IsAtEnd: Boolean;
begin
  Result := FCursor > Length(FTag);
end;

function TAttributeScanner.IsWhitespace: Boolean;
begin
  Result := CharInSet(FTag[FCursor], [' ', #9, #10, #13]);
end;

procedure TAttributeScanner.SkipWhitespace;
begin
  while not IsAtEnd and IsWhitespace do
    Inc(FCursor);
end;

function TAttributeScanner.ReadName: string;
begin
  const NameStart = FCursor;
  while not IsAtEnd and not IsWhitespace and not CharInSet(FTag[FCursor], ['=', '/', '>']) do
    Inc(FCursor);

  Result := Copy(FTag, NameStart, FCursor - NameStart);
end;

function TAttributeScanner.TryReadQuotedValue(out RawValue: string): Boolean;
begin
  RawValue := '';
  if IsAtEnd or not CharInSet(FTag[FCursor], ['"', '''']) then
    Exit(False);

  const Quote = FTag[FCursor];
  const ValueStart = FCursor + 1;
  const ClosingQuote = Pos(Quote, FTag, ValueStart);
  const IsUnterminated = (ClosingQuote = 0);
  if IsUnterminated then
    Exit(False);

  RawValue := Copy(FTag, ValueStart, ClosingQuote - ValueStart);
  FCursor := ClosingQuote + 1;
  Result := True;
end;

{ TXmlElement }

function TXmlElement.Attribute(const Name: string): string;
begin
  Result := TXml.AttributeValue(OpenTag, Name);
end;

{ TXml }

class function TXml.Escape(const Value: string): string;
begin
  const ValueLength = Length(Value);

  var Index := 1;
  while (Index <= ValueLength) and IsWrittenUnchanged(Value, Index) do
    Inc(Index);

  const IsUnchanged = (Index > ValueLength);
  if IsUnchanged then
    Exit(Value);

  const Builder = TStringBuilder.Create(ValueLength);
  try
    Builder.Append(Value, 0, Index - 1);

    while Index <= ValueLength do
    begin
      if IsSurrogatePairAt(Value, Index) then
      begin
        Builder.Append(Value, Index - 1, SurrogatePairLength);
        Inc(Index, SurrogatePairLength);
      end
      else
      begin
        AppendEscaped(Builder, Value[Index]);
        Inc(Index);
      end;
    end;

    Result := Builder.ToString;
  finally
    Builder.Free;
  end;
end;

class function TXml.IsWrittenUnchanged(const Value: string; const Index: Integer): Boolean;
begin
  const Character     = Value[Index];
  const IsMarkup      = CharInSet(Character, ['&', '<', '>', '"', '''']);
  const IsXmlText     = IsXmlCharacter(Ord(Character));
  Result := (IsXmlText and not IsMarkup);
end;

class function TXml.IsSurrogatePairAt(const Value: string; const Index: Integer): Boolean;
begin
  const HasNext = (Index < Length(Value));
  Result := (HasNext and Value[Index].IsHighSurrogate and Value[Index + 1].IsLowSurrogate);
end;

class procedure TXml.AppendEscaped(const Builder: TStringBuilder; const Character: Char);
begin
  case Character of
    '&'  : Builder.Append('&amp;');
    '<'  : Builder.Append('&lt;');
    '>'  : Builder.Append('&gt;');
    '"'  : Builder.Append('&quot;');
    '''' : Builder.Append('&apos;');
  else
    if IsXmlCharacter(Ord(Character)) then
      Builder.Append(Character);
  end;
end;

class function TXml.Unescape(const Value: string): string;
begin
  const HasReference = (Pos(ReferenceStart, Value) > 0);
  if not HasReference then
    Exit(Value);

  const ValueLength = Length(Value);
  const Builder     = TStringBuilder.Create(ValueLength);
  try
    var Cursor := 1;
    while Cursor <= ValueLength do
    begin
      var Decoded: string;
      var ReferenceEnd: Integer;
      if TryDecodeReference(Value, Cursor, Decoded, ReferenceEnd) then
      begin
        Builder.Append(Decoded);
        Cursor := ReferenceEnd + 1;
      end
      else
      begin
        Builder.Append(Value[Cursor]);
        Inc(Cursor);
      end;
    end;

    Result := Builder.ToString;
  finally
    Builder.Free;
  end;
end;

class function TXml.TryDecodeReference(const Value: string; const Start: Integer; out Decoded: string;
                                       out ReferenceEnd: Integer): Boolean;
begin
  Decoded      := '';
  ReferenceEnd := 0;

  const IsReferenceStart = (Value[Start] = ReferenceStart);
  if not IsReferenceStart then
    Exit(False);

  const NameCandidate = Copy(Value, Start + 1, MaxReferenceNameLength + 1);
  const NameLength    = Pos(ReferenceTerminator, NameCandidate) - 1;
  const IsClosed      = (NameLength > 0);
  if not IsClosed then
    Exit(False);

  const Name = Copy(NameCandidate, 1, NameLength);
  Result := (TryDecodeEntity(Name, Decoded) or TryDecodeCharacterReference(Name, Decoded));
  if Result then
    ReferenceEnd := Start + NameLength + 1;
end;

class function TXml.TryDecodeEntity(const Name: string; out Decoded: string): Boolean;
begin
  Decoded := '';

  const EntityIndex = IndexStr(Name, PredefinedEntityNames);
  Result := (EntityIndex >= 0);
  if Result then
    Decoded := PredefinedEntityCharacters[EntityIndex];
end;

class function TXml.TryDecodeCharacterReference(const Name: string; out Decoded: string): Boolean;
begin
  Decoded := '';

  const IsCharacterReference = Name.StartsWith(CharacterReferenceMarker);
  if not IsCharacterReference then
    Exit(False);

  var CodePoint: Integer;
  var IsParsed: Boolean;
  const IsHexadecimal = Name.StartsWith(HexadecimalReferenceMarker);
  if IsHexadecimal then
  begin
    const HexadecimalDigits = Name.Substring(HexadecimalMarkerLength);
    IsParsed := TryParseCodePoint(HexadecimalDigits, HexadecimalBase, CodePoint);
  end
  else
  begin
    const DecimalDigits = Name.Substring(CharacterMarkerLength);
    IsParsed := TryParseCodePoint(DecimalDigits, DecimalBase, CodePoint);
  end;

  Result := (IsParsed and IsXmlCharacter(CodePoint));
  if Result then
    Decoded := Char.ConvertFromUtf32(UCS4Char(CodePoint));
end;

class function TXml.TryParseCodePoint(const Digits: string; const Base: Integer; out CodePoint: Integer): Boolean;
begin
  CodePoint := 0;
  if Digits.IsEmpty then
    Exit(False);

  for var Digit in Digits do
  begin
    const DigitValue   = DigitValueOf(Digit);
    const IsValidDigit = ((DigitValue <> NoDigit) and (DigitValue < Base));
    if not IsValidDigit then
      Exit(False);

    CodePoint := CodePoint * Base + DigitValue;
    const IsAboveMaxCodePoint = (CodePoint > MaxCodePoint);
    if IsAboveMaxCodePoint then
      Exit(False);
  end;

  Result := True;
end;

class function TXml.DigitValueOf(const Digit: Char): Integer;
begin
  case Digit of
    '0'..'9': Result := Ord(Digit) - Ord('0');
    'a'..'f': Result := Ord(Digit) - Ord('a') + FirstLetterDigitValue;
    'A'..'F': Result := Ord(Digit) - Ord('A') + FirstLetterDigitValue;
  else
    Result := NoDigit;
  end;
end;

class function TXml.IsXmlCharacter(const CodePoint: Integer): Boolean;
begin
  case CodePoint of
    $9, $A, $D, $20..$D7FF, $E000..$FFFD, $10000..MaxCodePoint:
      Result := True;
  else
    Result := False;
  end;
end;

class function TXml.AttributeValue(const StartTag, Name: string): string;
begin
  if not TryGetAttribute(StartTag, Name, Result) then
    Result := '';
end;

class function TXml.TryGetAttribute(const StartTag, Name: string; out Value: string): Boolean;
begin
  Value := '';

  var Scanner := TAttributeScanner.Create(StartTag);
  var AttributeName: string;
  var RawValue: string;
  while Scanner.TryReadNext(AttributeName, RawValue) do
  begin
    const IsRequestedAttribute = (AttributeName = Name);
    if IsRequestedAttribute then
    begin
      Value := Unescape(RawValue);
      Exit(True);
    end;
  end;

  Result := False;
end;

class function TXml.PrefixOf(const Xml, NamespaceUri: string): string;
begin
  const EscapedUri = TRegEx.Escape(NamespaceUri);
  const Pattern = Format('\sxmlns(?::([^\s=/>]+))?\s*=\s*(["''])%s\2', [EscapedUri]);
  const Declaration = TRegEx.Match(Xml, Pattern);
  if not Declaration.Success then
    Exit('');

  const Prefix = Declaration.Groups[1].Value;
  if Prefix.IsEmpty then
    Exit('');

  Result := Prefix + ':';
end;

class function TXml.BooleanOf(const Value: string; const Default: Boolean): Boolean;
begin
  if (Value = '1') or (Value = 'true') then
    Exit(True);

  if (Value = '0') or (Value = 'false') then
    Exit(False);

  Result := Default;
end;

class function TXml.TryFindElement(const Xml, ElementName: string; out Element: TXmlElement): Boolean;
begin
  const Elements = FindElements(Xml, ElementName);
  Result := (Length(Elements) > 0);
  if Result then
    Element := Elements[0];
end;

class function TXml.IsTagNameEnd(const Value: Char): Boolean;
begin
  Result := CharInSet(Value, [' ', #9, #10, #13, '>', '/']);
end;

class function TXml.ScanTagEnd(const Xml: string; TagStart: Integer): Integer;
begin
  var Quote := #0;

  for var I := TagStart to Length(Xml) do
  begin
    var Current := Xml[I];

    if Quote <> #0 then
    begin
      if Current = Quote then
        Quote := #0;
    end
    else if CharInSet(Current, ['"', '''']) then
      Quote := Current
    else if Current = '>' then
      Exit(I);
  end;

  Result := 0;
end;

class function TXml.CloseTagEnd(const Xml, ClosePrefix: string; const Cursor: Integer): Integer;
begin
  if Copy(Xml, Cursor, Length(ClosePrefix)) <> ClosePrefix then
    Exit(0);

  var TagEnd := Cursor + Length(ClosePrefix);
  while (TagEnd <= Length(Xml)) and CharInSet(Xml[TagEnd], [' ', #9, #10, #13]) do
    Inc(TagEnd);

  const IsCloseTag = (TagEnd <= Length(Xml)) and (Xml[TagEnd] = '>');
  if IsCloseTag then
    Result := TagEnd
  else
    Result := 0;
end;

class function TXml.FindElements(const Xml, ElementName: string): TArray<TXmlElement>;
begin
  var OpenPrefix := '<' + ElementName;
  var ClosePrefix := '</' + ElementName;

  var Elements := TList<TXmlElement>.Create;
  try
    var Depth := 0;
    var ElementStart := 0;
    var ContentStart := 0;
    var Cursor := 1;

    while Cursor <= Length(Xml) do
    begin
      if Xml[Cursor] <> '<' then
      begin
        Inc(Cursor);
        Continue;
      end;

      var CloseEnd := 0;
      if Depth > 0 then
        CloseEnd := CloseTagEnd(Xml, ClosePrefix, Cursor);

      if CloseEnd > 0 then
      begin
        Dec(Depth);

        if Depth = 0 then
        begin
          var Element: TXmlElement;
          Element.StartPos := ElementStart;
          Element.EndPos := CloseEnd + 1;
          Element.OpenTag := Copy(Xml, ElementStart, ContentStart - ElementStart);
          Element.Inner := Copy(Xml, ContentStart, Cursor - ContentStart);
          Elements.Add(Element);
        end;

        Cursor := CloseEnd + 1;
        Continue;
      end;

      var IsOpenTag := (Copy(Xml, Cursor, Length(OpenPrefix)) = OpenPrefix) and
        (Cursor + Length(OpenPrefix) <= Length(Xml)) and
        IsTagNameEnd(Xml[Cursor + Length(OpenPrefix)]);

      if not IsOpenTag then
      begin
        Inc(Cursor);
        Continue;
      end;

      var TagEnd := ScanTagEnd(Xml, Cursor);
      if TagEnd = 0 then
        Break;

      if Xml[TagEnd - 1] = '/' then
      begin
        if Depth = 0 then
        begin
          var Element: TXmlElement;
          Element.StartPos := Cursor;
          Element.EndPos := TagEnd + 1;
          Element.OpenTag := Copy(Xml, Cursor, TagEnd - Cursor + 1);
          Element.Inner := '';
          Elements.Add(Element);
        end;
      end
      else
      begin
        if Depth = 0 then
        begin
          ElementStart := Cursor;
          ContentStart := TagEnd + 1;
        end;
        Inc(Depth);
      end;

      Cursor := TagEnd + 1;
    end;

    Result := Elements.ToArray;
  finally
    Elements.Free;
  end;
end;

class function TXml.ReplaceElements(const Xml: string; const Elements: TArray<TXmlElement>;
  const GetReplacement: TFunc<TXmlElement, string>): string;
begin
  if Length(Elements) = 0 then
    Exit(Xml);

  var Builder := TStringBuilder.Create;
  try
    var Cursor := 1;

    for var Element in Elements do
    begin
      Builder.Append(Copy(Xml, Cursor, Element.StartPos - Cursor));

      if Assigned(GetReplacement) then
        Builder.Append(GetReplacement(Element));

      Cursor := Element.EndPos;
    end;

    Builder.Append(Copy(Xml, Cursor, Length(Xml) - Cursor + 1));

    Result := Builder.ToString;
  finally
    Builder.Free;
  end;
end;

class function TXml.RemoveElements(const Xml: string; const Elements: TArray<TXmlElement>): string;
begin
  Result := ReplaceElements(Xml, Elements, nil);
end;

class function TXml.SelectAlternateContentBranch(const AlternateContentXml: string): string;
begin
  var Choices := FindElements(AlternateContentXml, ElementChoice);
  if Length(Choices) > 0 then
    Exit(Choices[0].Inner);

  var Fallbacks := FindElements(AlternateContentXml, ElementFallback);
  if Length(Fallbacks) > 0 then
    Exit(Fallbacks[0].Inner);

  Result := '';
end;

class function TXml.ReduceAlternateContent(const Xml: string): string;
begin
  Result := ReduceAlternateContent(Xml, TPackageReadLimits.DefaultMaxNestingDepth);
end;

class function TXml.ReduceAlternateContent(const Xml: string; const MaxNestingDepth: Integer): string;
begin
  const OutermostDepth = 1;
  Result := ReduceAlternateContentLevel(Xml, MaxNestingDepth, OutermostDepth);
end;

class function TXml.ReduceAlternateContentLevel(const Xml: string; const MaxNestingDepth, Depth: Integer): string;
begin
  const Elements = FindElements(Xml, ElementAlternateContent);
  const HasAlternateContent = (Length(Elements) > 0);
  if not HasAlternateContent then
    Exit(Xml);

  const IsTooDeep = (Depth > MaxNestingDepth);
  if IsTooDeep then
    raise ENestingTooDeep.CreateFmt(AlternateContentTooDeepMessage, [MaxNestingDepth]);

  Result := ReplaceElements(Xml, Elements,
    function(Element: TXmlElement): string
    begin
      const Branch = TXml.SelectAlternateContentBranch(Element.Inner);
      Result := TXml.ReduceAlternateContentLevel(Branch, MaxNestingDepth, Depth + 1);
    end);
end;

end.
