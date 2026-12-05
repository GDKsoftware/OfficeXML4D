unit Office4D.PowerPoint.XmlChildren;

interface

uses
  Office4D.Xml;

type
  /// <summary>
  /// Finds the direct children of an element. TXml.FindElements finds an
  /// element at any depth, so looking for a:solidFill in p:spPr would also
  /// meet the fill of the outline (a:ln) inside it; these helpers only look
  /// at the element's own children.
  /// </summary>
  TXmlChildren = record
  private
    class function SkipMarkup(const Xml: string; const Cursor: Integer): Integer; static;
    class function TagEnd(const Xml: string; const TagStart: Integer): Integer; static;
    class function MatchingCloseEnd(const Xml: string; const ContentStart: Integer; out CloseStart: Integer): Integer; static;
  public
    /// <summary>
    /// Every direct child element of the element whose content is Xml, in
    /// document order.
    /// </summary>
    class function All(const Xml: string): TArray<TXmlElement>; static;

    /// <summary>
    /// The direct children named Name (prefix included), in document order.
    /// </summary>
    class function Named(const Xml, Name: string): TArray<TXmlElement>; static;

    /// <summary>
    /// The first direct child named Name.
    /// </summary>
    class function TryGet(const Xml, Name: string; out Child: TXmlElement): Boolean; static;

    /// <summary>
    /// Follows Names from child to child: TryGetPath(Xml, ['p:spPr', 'a:xfrm'])
    /// finds the a:xfrm of the p:spPr that is a child of Xml's element.
    /// </summary>
    class function TryGetPath(const Xml: string; const Names: array of string; out Child: TXmlElement): Boolean; static;

    /// <summary>
    /// The element name of Element as written, prefix included.
    /// </summary>
    class function NameOf(const Element: TXmlElement): string; static;
  end;

implementation

uses
  System.SysUtils;

const
  CommentStart = '<!--';
  CommentEnd = '-->';
  NameDelimiters = [' ', #9, #10, #13, '>', '/'];

{ TXmlChildren }

class function TXmlChildren.All(const Xml: string): TArray<TXmlElement>;
begin
  Result := [];
  var Cursor := 1;

  while Cursor <= Length(Xml) do
  begin
    if Xml[Cursor] <> '<' then
    begin
      Inc(Cursor);
      Continue;
    end;

    const MarkupEnd = SkipMarkup(Xml, Cursor);
    if MarkupEnd > 0 then
    begin
      Cursor := MarkupEnd;
      Continue;
    end;

    const OpenEnd = TagEnd(Xml, Cursor);
    if OpenEnd = 0 then
      Break;

    var Child: TXmlElement;
    Child.StartPos := Cursor;
    Child.OpenTag := Copy(Xml, Cursor, OpenEnd - Cursor + 1);

    const IsSelfClosing = (Xml[OpenEnd - 1] = '/');
    if IsSelfClosing then
    begin
      Child.Inner := '';
      Child.EndPos := OpenEnd + 1;
    end
    else
    begin
      var CloseStart: Integer;
      const CloseEnd = MatchingCloseEnd(Xml, OpenEnd + 1, CloseStart);
      if CloseEnd = 0 then
        Break;

      Child.Inner := Copy(Xml, OpenEnd + 1, CloseStart - OpenEnd - 1);
      Child.EndPos := CloseEnd + 1;
    end;

    Result := Result + [Child];
    Cursor := Child.EndPos;
  end;
end;

// Comments, processing instructions, declarations and stray closing tags
// are no elements. Returns the position after them, or 0 at an element.
class function TXmlChildren.SkipMarkup(const Xml: string; const Cursor: Integer): Integer;
begin
  const IsComment = (Copy(Xml, Cursor, Length(CommentStart)) = CommentStart);
  if IsComment then
  begin
    const CommentClose = Pos(CommentEnd, Xml, Cursor + Length(CommentStart));
    if CommentClose = 0 then
      Exit(Length(Xml) + 1);
    Exit(CommentClose + Length(CommentEnd));
  end;

  const IsOtherMarkup = ((Cursor < Length(Xml)) and CharInSet(Xml[Cursor + 1], ['?', '!', '/']));
  if not IsOtherMarkup then
    Exit(0);

  const MarkupEnd = TagEnd(Xml, Cursor);
  if MarkupEnd = 0 then
    Exit(Length(Xml) + 1);
  Result := MarkupEnd + 1;
end;

class function TXmlChildren.TagEnd(const Xml: string; const TagStart: Integer): Integer;
begin
  var Quote := #0;
  for var Index := TagStart to Length(Xml) do
  begin
    const Current = Xml[Index];
    if Quote <> #0 then
    begin
      if Current = Quote then
        Quote := #0;
    end
    else if CharInSet(Current, ['"', '''']) then
    begin
      Quote := Current;
    end
    else if Current = '>' then
    begin
      Exit(Index);
    end;
  end;
  Result := 0;
end;

// Walks the content of an element, counting nested elements, to the closing
// tag at its own level. Returns the position of that tag's '>' and, in
// CloseStart, the position of its '<'.
class function TXmlChildren.MatchingCloseEnd(const Xml: string; const ContentStart: Integer; out CloseStart: Integer): Integer;
begin
  CloseStart := 0;
  var Depth := 1;
  var Cursor := ContentStart;

  while Cursor <= Length(Xml) do
  begin
    if Xml[Cursor] <> '<' then
    begin
      Inc(Cursor);
      Continue;
    end;

    const IsComment = (Copy(Xml, Cursor, Length(CommentStart)) = CommentStart);
    if IsComment then
    begin
      Cursor := SkipMarkup(Xml, Cursor);
      Continue;
    end;

    const MarkupEnd = TagEnd(Xml, Cursor);
    if MarkupEnd = 0 then
      Exit(0);

    const IsClosing = ((Cursor < Length(Xml)) and (Xml[Cursor + 1] = '/'));
    const IsDeclaration = ((Cursor < Length(Xml)) and CharInSet(Xml[Cursor + 1], ['?', '!']));
    const IsSelfClosing = (Xml[MarkupEnd - 1] = '/');

    if IsClosing then
    begin
      Dec(Depth);
      if Depth = 0 then
      begin
        CloseStart := Cursor;
        Exit(MarkupEnd);
      end;
    end
    else if not (IsDeclaration or IsSelfClosing) then
    begin
      Inc(Depth);
    end;

    Cursor := MarkupEnd + 1;
  end;

  Result := 0;
end;

class function TXmlChildren.Named(const Xml, Name: string): TArray<TXmlElement>;
begin
  Result := [];
  for var Child in All(Xml) do
  begin
    if NameOf(Child) = Name then
      Result := Result + [Child];
  end;
end;

class function TXmlChildren.TryGet(const Xml, Name: string; out Child: TXmlElement): Boolean;
begin
  for var Candidate in All(Xml) do
  begin
    if NameOf(Candidate) = Name then
    begin
      Child := Candidate;
      Exit(True);
    end;
  end;
  Result := False;
end;

class function TXmlChildren.TryGetPath(const Xml: string; const Names: array of string; out Child: TXmlElement): Boolean;
begin
  var Content := Xml;
  for var Name in Names do
  begin
    if not TryGet(Content, Name, Child) then
      Exit(False);
    Content := Child.Inner;
  end;
  Result := (Length(Names) > 0);
end;

class function TXmlChildren.NameOf(const Element: TXmlElement): string;
begin
  var NameEnd := 2;
  const Tag = Element.OpenTag;
  while (NameEnd <= Tag.Length) and not CharInSet(Tag[NameEnd], NameDelimiters) do
    Inc(NameEnd);

  Result := Copy(Tag, 2, NameEnd - 2);
end;

end.
