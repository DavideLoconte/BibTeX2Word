'------------------------------------------------------------------------------
' Title: BibTeX to Word Bibliography Importer
' Description: A VBA script to import BibTeX citations into Word's bibliography.
' Author: Davide Loconte
' Date: 12/07/2024
'
' Copyright (c) 2024 Davide Loconte
'
' This program is free software: you can redistribute it and/or modify
' it under the terms of the GNU General Public License as published by
' the Free Software Foundation, either version 3 of the License, or
' (at your option) any later version.
'
' This program is distributed in the hope that it will be useful,
' but WITHOUT ANY WARRANTY; without even the implied warranty of
' MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
' GNU General Public License for more details.
'
' You should have received a copy of the GNU General Public License
' along with this program. If not, see <https://www.gnu.org/licenses/>.
'------------------------------------------------------------------------------

Sub TransformIntoCitation()
    If Selection.Type = wdSelectionNormal And Len(Trim(Selection.Text)) > 0 Then
        ParseCitation (Selection.Text)
    Else
        MsgBox "Select the BibTeX text to convert before running this command."
    End If
End Sub

Sub PasteIntoCitation()
    ' Using MSForms.DataObject require “Microsoft Forms 2.0 Object Library”
    ' If you cannot find the tool in reference list, import FM20.DLL file from the system32
    Dim objData As New MSForms.DataObject
    Dim strText
    objData.GetFromClipboard
    strText = objData.GetText()
    ParseCitation (strText)
End Sub

' ------------------------------------------------------------------------------
' Private
' ------------------------------------------------------------------------------

' A parsed entry's fields are held in a Collection (raw bibtex value per
' field name, keyed lowercase). A Custom "Type" is deliberately NOT used
' here: VBA only allows Type declarations in standard modules, not in a
' document/class module (e.g. ThisDocument) - and this macro often ends up
' pasted into whichever module a given Word setup happens to use. Collection
' is a built-in VBA object with no such restriction and no extra reference
' needed (unlike Scripting.Dictionary, which isn't available on macOS).
Sub ParseCitation(bibTeX As String)
    Dim xml As String
    Dim fields As New Collection
    Dim entryType As String
    Dim citationKey As String

    Dim citationTag As String
    Dim citationClass As String
    Dim author As String
    Dim editor As String
    Dim translator As String
    Dim standardNumber As String
    Dim institution As String
    Dim thesisType As String
    Dim bookTitle As String

    ' If more than one entry (or stray text) was selected/pasted, only the
    ' first "@type{...}" entry is parsed - otherwise a field missing from
    ' the first entry could pick up a value from a later, unrelated one.
    bibTeX = ExtractFirstEntry(bibTeX)
    ParseBibEntry bibTeX, fields, entryType, citationKey
    citationClass = MapEntryType(entryType)

    If citationClass = "" Then
        MsgBox "Invalid bibTeX reference: " & bibTeX
    Else

        Dim authorTagName As String
        authorTagName = "Author"
        ' Word's Patent source type expects the person list under
        ' <b:Inventor>, not <b:Author> - without this the inventor name
        ' silently fails to show in a patent citation.
        If citationClass = "Patent" Then authorTagName = "Inventor"

        citationTag = SanitizeTag(citationKey)
        author = GetAuthorXML(fields, authorTagName)
        editor = GetPersonXML(fields, "editor", "Editor")
        translator = GetPersonXML(fields, "translator", "Translator")

        ' Word's own bibliography schema wraps ALL contributor roles
        ' (Author, Editor, Translator...) together inside one outer
        ' <b:Author> container - confirmed against Microsoft's documented
        ' example, which for a single author looks like
        ' <b:Author><b:Author><b:NameList>...</b:NameList></b:Author></b:Author>.
        ' author/editor/translator here already carry their own inner tag
        ' (<b:Author>/<b:Inventor>, <b:Editor>, <b:Translator>) - they just
        ' need to be concatenated inside that shared outer wrapper.
        Dim contributors As String
        contributors = author
        ' GetAuthorXML already falls back to "editor" when "author" is
        ' absent, so only add a distinct <b:Editor> when both exist
        ' (e.g. a book chapter with its own author plus the volume editor).
        If LookupField(fields, "author") <> "" And editor <> "" Then contributors = contributors & editor
        If translator <> "" Then contributors = contributors & translator

        xml = "<b:Source xmlns:b=""http://schemas.openxmlformats.org/officeDocument/2006/bibliography"">" & vbCrLf
        xml = xml & "  <b:Tag>" & citationTag & "</b:Tag>" & vbCrLf
        xml = xml & "  <b:SourceType>" & citationClass & "</b:SourceType>" & vbCrLf
        If contributors <> "" Then xml = xml & "  <b:Author>" & contributors & "</b:Author>" & vbCrLf

        AppendField xml, fields, "title", "Title"
        AppendField xml, fields, "year", "Year"
        AppendField xml, fields, "address", "City"
        AppendField xml, fields, "publisher", "Publisher"
        AppendField xml, fields, "edition", "Edition"
        AppendField xml, fields, "volume", "Volume"
        AppendField xml, fields, "volumes", "NumberVolumes"
        AppendField xml, fields, "chapter", "ChapterNumber"
        AppendField xml, fields, "month", "Month"
        AppendField xml, fields, "note", "Comments"
        AppendField xml, fields, "url", "URL"

        standardNumber = GetField(fields, "isbn")
        If standardNumber = "" Then standardNumber = GetField(fields, "issn")
        If standardNumber <> "" Then xml = xml & "  <b:StandardNumber>" & standardNumber & "</b:StandardNumber>" & vbCrLf

        If citationClass = "JournalArticle" Then
            AppendField xml, fields, "pages", "Pages"
            AppendField xml, fields, "journal", "JournalName"
            AppendField xml, fields, "number", "Issue"
        End If

        If citationClass = "BookSection" Then
            bookTitle = GetField(fields, "booktitle")
            If bookTitle <> "" Then xml = xml & "  <b:BookTitle>" & bookTitle & "</b:BookTitle>" & vbCrLf
            AppendField xml, fields, "pages", "Pages"
        End If

        If citationClass = "ConferenceProceedings" Then
            bookTitle = GetField(fields, "booktitle")
            If bookTitle <> "" Then xml = xml & "  <b:ConferenceName>" & bookTitle & "</b:ConferenceName>" & vbCrLf
            AppendField xml, fields, "pages", "Pages"
        End If

        If citationClass = "Report" Then
            institution = GetField(fields, "institution")
            If institution = "" Then institution = GetField(fields, "school")
            If institution <> "" Then xml = xml & "  <b:Institution>" & institution & "</b:Institution>" & vbCrLf

            thesisType = GetField(fields, "type")
            If thesisType = "" Then
                If entryType = "phdthesis" Then thesisType = "PhD dissertation"
                If entryType = "mastersthesis" Then thesisType = "Master's thesis"
            End If
            If thesisType <> "" Then xml = xml & "  <b:ThesisType>" & thesisType & "</b:ThesisType>" & vbCrLf
        End If

        If citationClass = "Patent" Then
            AppendField xml, fields, "number", "PatentNumber"
        End If

        xml = xml & "</b:Source>"

        InsertBibCitation citationTag, xml
    End If
End Sub

' Appends "  <b:xmlTag>value</b:xmlTag>" to xml when fields has fieldName set.
Sub AppendField(ByRef xml As String, fields As Collection, fieldName As String, xmlTag As String)
    Dim val As String
    val = GetField(fields, fieldName)
    If val <> "" Then xml = xml & "  <b:" & xmlTag & ">" & val & "</b:" & xmlTag & ">" & vbCrLf
End Sub

' Returns just the "@type{...}" span of the first entry in bibTeX, matching
' braces to find its end. Falls back to the whole string if it doesn't look
' like a well-formed entry (malformed input is caught downstream as before).
Function ExtractFirstEntry(bibTeX As String) As String
    Dim atPos As Integer
    Dim bracePos As Integer
    Dim endPos As Integer

    atPos = InStr(bibTeX, "@")
    If atPos = 0 Then
        ExtractFirstEntry = bibTeX
        Exit Function
    End If

    bracePos = InStr(atPos, bibTeX, "{")
    If bracePos = 0 Then
        ExtractFirstEntry = bibTeX
        Exit Function
    End If

    endPos = FindMatchingBrace(bibTeX, bracePos)
    If endPos = 0 Then
        ExtractFirstEntry = bibTeX
    Else
        ExtractFirstEntry = Mid(bibTeX, atPos, endPos - atPos + 1)
    End If
End Function

' The real tokenizer: walks a single "@type{key, field = value, ...}" entry
' once, splitting it into the citation key and a flat set of field/value
' pairs. Unlike scanning for a field name as a substring of the whole entry,
' a name is only ever recognized in the correct syntactic slot (right after
' "{" or "," at the entry's top brace level, followed by "="), so a plain
' English word inside a title/note - even one that happens to equal a field
' name like "type" or "note" - can no longer be mistaken for a field key.
' bibTeX must already be scoped to one entry (see ExtractFirstEntry).
Sub ParseBibEntry(bibTeX As String, fields As Collection, ByRef entryType As String, ByRef citationKey As String)
    Dim bracePos As Integer
    Dim endBrace As Integer
    Dim pos As Integer
    Dim keyStart As Integer

    entryType = GetRawEntryType(bibTeX)
    citationKey = ""

    bracePos = InStr(bibTeX, "{")
    If bracePos = 0 Then Exit Sub

    endBrace = FindMatchingBrace(bibTeX, bracePos)
    If endBrace = 0 Then endBrace = Len(bibTeX) + 1

    pos = bracePos + 1

    ' Citation key: everything up to the first top-level comma.
    keyStart = pos
    Do While pos < endBrace And Mid(bibTeX, pos, 1) <> ","
        pos = pos + 1
    Loop
    citationKey = Trim(Mid(bibTeX, keyStart, pos - keyStart))
    If pos < endBrace Then pos = pos + 1 ' skip the comma

    Do While pos < endBrace
        Do While pos < endBrace And (CharIsWhitespace(Mid(bibTeX, pos, 1)) Or Mid(bibTeX, pos, 1) = ",")
            pos = pos + 1
        Loop
        If pos >= endBrace Then Exit Do

        Dim nameStart As Integer
        nameStart = pos
        Do While pos < endBrace And CharIsWordChar(Mid(bibTeX, pos, 1))
            pos = pos + 1
        Loop

        If pos = nameStart Then
            ' Not a valid field-name character here (e.g. a stray "#" from
            ' unsupported bibtex string concatenation) - skip it and keep
            ' looking for the next field instead of losing the rest of
            ' the entry.
            pos = pos + 1
        Else
            Dim fieldName As String
            fieldName = Mid(bibTeX, nameStart, pos - nameStart)

            Do While pos < endBrace And CharIsWhitespace(Mid(bibTeX, pos, 1))
                pos = pos + 1
            Loop

            If pos < endBrace And Mid(bibTeX, pos, 1) = "=" Then
                pos = pos + 1
                Do While pos < endBrace And CharIsWhitespace(Mid(bibTeX, pos, 1))
                    pos = pos + 1
                Loop

                Dim fieldValue As String
                Dim ch As String
                Dim valueEnd As Integer
                ch = Mid(bibTeX, pos, 1)

                If ch = "{" Then
                    fieldValue = ReadBracedValue(bibTeX, pos, valueEnd)
                    pos = valueEnd + 1
                ElseIf ch = """" Then
                    fieldValue = ReadQuotedValue(bibTeX, pos, valueEnd)
                    pos = valueEnd + 1
                Else
                    fieldValue = ReadUnboundedValue(bibTeX, pos, valueEnd)
                    pos = valueEnd
                End If

                AddFieldToEntry fields, fieldName, fieldValue
            End If
            ' No "=" after the name: not a real field (malformed entry) -
            ' just continue scanning from here.
        End If
    Loop
End Sub

' Collection keys must be unique, so a repeated field name (malformed
' entry) is silently ignored - first occurrence wins, same as before.
Sub AddFieldToEntry(fields As Collection, fieldName As String, fieldValue As String)
    Dim key As String
    key = LCase(fieldName)
    If Not FieldExists(fields, key) Then
        fields.Add fieldValue, key
    End If
End Sub

Function FieldExists(fields As Collection, key As String) As Boolean
    Dim dummy As String
    On Error Resume Next
    Err.Clear
    dummy = fields(key)
    FieldExists = (Err.Number = 0)
    On Error GoTo 0
End Function

' Raw (un-escaped) field value, or "" if the entry has no such field.
' Field names are matched case-insensitively, same as real bibtex.
Function LookupField(fields As Collection, fieldName As String) As String
    Dim key As String
    key = LCase(fieldName)
    LookupField = ""
    On Error Resume Next
    LookupField = fields(key)
    On Error GoTo 0
End Function

Function GetField(fields As Collection, fieldName As String) As String
    GetField = EscapeXMLSpecialChars(LookupField(fields, fieldName))
End Function

' Given the position of a "{", returns the position of its matching "}"
' (brace-depth aware), or 0 if unbalanced. A backslash-escaped brace (\{ or
' \}, used in LaTeX to print a literal brace) is skipped rather than
' counted, so it can't desync the depth count and corrupt the rest of the
' entry/field boundary detection.
Function FindMatchingBrace(bibTeX As String, firstBracket As Integer) As Integer
    Dim i As Integer
    Dim ch As String
    Dim levels As Integer

    levels = 0
    i = firstBracket
    Do While i <= Len(bibTeX)
        ch = Mid(bibTeX, i, 1)

        If ch = "\" And (Mid(bibTeX, i + 1, 1) = "{" Or Mid(bibTeX, i + 1, 1) = "}") Then
            i = i + 2
        Else
            If ch = "{" Then
                levels = levels + 1
            ElseIf ch = "}" Then
                levels = levels - 1
            End If
            If levels = 0 Then
                FindMatchingBrace = i
                Exit Function
            End If
            i = i + 1
        End If
    Loop

    FindMatchingBrace = 0
End Function

Function GetRawEntryType(bibTeX As String) As String
    Dim startPos As Integer
    Dim endPos As Integer
    Dim entryType As String

    startPos = InStr(bibTeX, "@") + 1
    endPos = InStr(bibTeX, "{")
    entryType = ""

    If startPos > 0 And endPos > startPos Then
        entryType = LCase(Trim(Mid(bibTeX, startPos, endPos - startPos)))
    End If

    GetRawEntryType = entryType
End Function

Function MapEntryType(entryType As String) As String
    Dim ret As String

    Select Case entryType
        Case "article"
            ret = "JournalArticle"
        Case "book"
            ret = "Book"
        Case "booklet", "inbook", "incollection"
            ret = "BookSection"
        Case "inproceedings", "conference", "proceedings", "collection"
            ret = "ConferenceProceedings"
        Case "manual", "techreport", "mastersthesis", "phdthesis", "unpublished"
            ret = "Report"
        Case "patent"
            ret = "Patent"
        Case "electronic"
            ret = "ElectronicSource"
        Case "online"
            ret = "InternetSite"
        Case "periodical"
            ret = "ArticleInAPeriodical"
        Case "misc"
            ret = "Misc"
    End Select

    MapEntryType = ret
End Function

' Word citation tags must not contain XML-special or arbitrary punctuation
' (bibtex keys often do, e.g. "smith:2020-ml"). Reuse CleanString to keep
' only alnum/extended-Latin chars, so the tag is safe both as XML text and
' as the Selection.Fields.Add tag argument.
Function SanitizeTag(rawTag As String) As String
    Dim clean As String
    clean = CleanString(rawTag)
    If clean = "" Then clean = "Ref" & Format(Now, "yyyymmddhhnnss")
    If Len(clean) > 32 Then clean = Left(clean, 32)
    SanitizeTag = clean
End Function

Function CharIsWordChar(ch As String) As Boolean
    If ch = "" Then
        CharIsWordChar = False
    ElseIf (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or ch = "_" Then
        CharIsWordChar = True
    Else
        CharIsWordChar = False
    End If
End Function

' Given the position of a "{" that opens a braced field value, returns the
' value inside it (nested braces included) and, via endPos, the position
' of the matching closing "}".
Function ReadBracedValue(bibTeX As String, openPos As Integer, ByRef endPos As Integer) As String
    endPos = FindMatchingBrace(bibTeX, openPos)
    If endPos > openPos Then
        ReadBracedValue = Mid(bibTeX, openPos + 1, endPos - openPos - 1)
    Else
        ReadBracedValue = ""
        endPos = openPos
    End If
End Function

' Given the position of the opening '"' of a quoted field value, returns the
' value inside it and, via endPos, the position of the closing '"'.
' Real bibtex protects a literal quote inside a "..."-delimited field by
' nesting it in braces ("a {"quoted"} b"), not backslash-escaping - so this
' tracks brace depth and only treats an unescaped quote at depth 0 as the
' terminator. A backslash-escaped quote (\") is still honored defensively
' (common in hand-edited .bib files) but is resolved to a plain quote
' immediately, rather than left in the output, so it can never later be
' misread by DecodeLatexAccents as a LaTeX accent command (e.g. \"unusual
' would otherwise become an umlaut-u instead of a literal quote).
Function ReadQuotedValue(bibTeX As String, firstQuote As Integer, ByRef endPos As Integer) As String
    Dim i As Integer
    Dim ch As String
    Dim nextCh As String
    Dim levels As Integer
    Dim ret As String
    Dim found As Boolean

    ret = ""
    found = False
    levels = 0
    i = firstQuote + 1

    Do While i <= Len(bibTeX)
        ch = Mid(bibTeX, i, 1)
        nextCh = Mid(bibTeX, i + 1, 1)

        If ch = "\" And nextCh = """" Then
            ret = ret & """"
            i = i + 2
        ElseIf ch = "\" And (nextCh = "{" Or nextCh = "}") Then
            ret = ret & ch & nextCh
            i = i + 2
        ElseIf ch = "{" Then
            levels = levels + 1
            ret = ret & ch
            i = i + 1
        ElseIf ch = "}" Then
            levels = levels - 1
            ret = ret & ch
            i = i + 1
        ElseIf ch = """" And levels = 0 Then
            found = True
            Exit Do
        Else
            ret = ret & ch
            i = i + 1
        End If
    Loop

    If found Then
        endPos = i
        ReadQuotedValue = ret
    Else
        endPos = firstQuote
        ReadQuotedValue = ""
    End If
End Function

' Given the position of the first character of an unquoted/unbraced value
' (e.g. "year = 2020"), returns the value and, via endPos, the position of
' whatever character ended it (whitespace, "," or the entry's own "}").
Function ReadUnboundedValue(bibTeX As String, startPos As Integer, ByRef endPos As Integer) As String
    Dim i As Integer
    Dim ch As String
    Dim found As Boolean

    found = False
    endPos = startPos

    For i = (startPos + 1) To Len(bibTeX)
        ch = Mid(bibTeX, i, 1)
        If CharIsWhitespace(ch) Or ch = "," Or ch = "}" Then
            endPos = i
            found = True
            Exit For
        End If
    Next i

    If found Then
        ReadUnboundedValue = Trim(Mid(bibTeX, startPos, endPos - startPos))
    Else
        endPos = Len(bibTeX) + 1
        ReadUnboundedValue = Trim(Mid(bibTeX, startPos, Len(bibTeX) - startPos + 1))
    End If
End Function

Function GetAuthorXML(fields As Collection, primaryTagName As String) As String
    ' Entries with no individual author (e.g. edited volumes/proceedings)
    ' commonly carry only "editor" - fall back to it instead of emitting
    ' an empty block. The fallback is always tagged Editor regardless of
    ' primaryTagName (an editor is never an "Inventor").
    GetAuthorXML = GetPersonXML(fields, "author", primaryTagName)
    If GetAuthorXML = "" Then
        GetAuthorXML = GetPersonXML(fields, "editor", "Editor")
    End If
End Function

Function GetPersonXML(fields As Collection, fieldName As String, tagName As String) As String
    Dim fieldValue As String
    fieldValue = GetField(fields, fieldName)

    If fieldValue = "" Then
        GetPersonXML = ""
    ElseIf InStr(fieldValue, "{") = 1 Then
        GetPersonXML = GetCorporateAuthor(fieldValue, tagName)
    Else
        GetPersonXML = GetAuthorNameList(fieldValue, tagName)
    End If
End Function

Function GetAuthorNameList(authorField As String, tagName As String) As String
    Dim authors() As String
    Dim i As Integer
    Dim xml As String
    Dim nameToken As String

    xml = "<b:" & tagName & "><b:NameList>"
    authors = Split(authorField, " and ")

    For i = LBound(authors) To UBound(authors)
        nameToken = CleanNameToken(authors(i))
        ' bibtex "and others" has no Word equivalent - just drop it rather
        ' than emit a fake "Others" person.
        If nameToken <> "" And LCase(nameToken) <> "others" Then
            xml = xml & FormatPersonXML(nameToken)
        End If
    Next i

    xml = xml & "</b:NameList></b:" & tagName & ">"
    GetAuthorNameList = xml
End Function

' Builds a single <b:Person> from one "and"-separated author token, handling
' the three bibtex name forms: "First Last", "Last, First" and
' "Last, Suffix, First" (e.g. "King, Jr., Martin Luther").
Function FormatPersonXML(nameToken As String) As String
    Dim nameParts() As String
    Dim last As String
    Dim first As String

    nameParts = Split(nameToken, ",")

    Select Case UBound(nameParts)
        Case 0
            last = CleanNameToken(GetLastToken(nameParts(0)))
            first = CleanNameToken(RemoveLastToken(nameParts(0)))
        Case 1
            last = CleanNameToken(nameParts(0))
            first = CleanNameToken(nameParts(1))
        Case Else
            last = CleanNameToken(nameParts(0))
            first = CleanNameToken(nameParts(UBound(nameParts)))
    End Select

    If first <> "" Then
        FormatPersonXML = "<b:Person><b:Last>" & EscapeXMLSpecialChars(last) & "</b:Last><b:First>" & EscapeXMLSpecialChars(first) & "</b:First></b:Person>"
    Else
        FormatPersonXML = "<b:Person><b:Last>" & EscapeXMLSpecialChars(last) & "</b:Last></b:Person>"
    End If
End Function

Function GetLastToken(s As String) As String
    Dim trimmed As String
    Dim spacePos As Integer

    trimmed = Trim(s)
    spacePos = InStrRev(trimmed, " ")

    If spacePos = 0 Then
        GetLastToken = trimmed
    Else
        GetLastToken = Mid(trimmed, spacePos + 1)
    End If
End Function

Function RemoveLastToken(s As String) As String
    Dim trimmed As String
    Dim spacePos As Integer

    trimmed = Trim(s)
    spacePos = InStrRev(trimmed, " ")

    If spacePos = 0 Then
        RemoveLastToken = ""
    Else
        RemoveLastToken = Trim(Left(trimmed, spacePos - 1))
    End If
End Function

' Unlike CleanString (which strips to alnum only, for use in Word tags),
' name parts must keep hyphens, apostrophes, periods and accents - e.g.
' "Jean-Paul", "O'Brien", "J.R.R.". This only normalizes stray whitespace/
' newlines that can appear when a bibtex author field wraps across lines.
Function CleanNameToken(s As String) As String
    Dim result As String

    result = Replace(s, vbCr, " ")
    result = Replace(result, vbLf, " ")
    result = Replace(result, vbTab, " ")
    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop

    CleanNameToken = Trim(result)
End Function

Function GetCorporateAuthor(authorField As String, tagName As String) As String
    Dim corporateAuthor As String
    Dim startPos As Integer
    Dim endPos As Integer

    startPos = InStr(authorField, "{")
    endPos = FindMatchingBrace(authorField, startPos)

    If startPos > 0 And endPos > startPos Then
        corporateAuthor = Mid(authorField, startPos + 1, endPos - startPos - 1)
    Else
        corporateAuthor = ""
    End If

    GetCorporateAuthor = "<b:" & tagName & "><b:Corporate>" & EscapeXMLSpecialChars(corporateAuthor) & "</b:Corporate></b:" & tagName & ">"
End Function

Function CleanString(str As String) As String
    Dim i As Integer
    Dim ch As String
    Dim resultStr As String

    resultStr = ""

    For i = 1 To Len(str)
        ch = Mid(str, i, 1)
        If (ch >= "A" And ch <= "Z") Or _
           (ch >= "a" And ch <= "z") Or _
           (ch >= "0" And ch <= "9") Or _
           (ch >= ChrW(192) And ch <= ChrW(382)) Then
            resultStr = resultStr & ch
        End If
    Next i

    CleanString = resultStr
End Function

Sub InsertBibCitation(citationTag As String, xml As String)
    If Not CitationTagExists(citationTag) Then
        ActiveDocument.Bibliography.Sources.Add xml
    End If
    Selection.Fields.Add Selection.Range, wdFieldCitation, citationTag
End Sub

Function CitationTagExists(citationTag As String) As Boolean
    Exists = False
    For i = 1 To ActiveDocument.Bibliography.Sources.Count
        If ActiveDocument.Bibliography.Sources(i).tag = citationTag Then
            Exists = True
            Exit For
        End If
    Next i
    CitationTagExists = Exists
End Function

Function CharIsWhitespace(ch As String) As Boolean
    If Not (ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf) Then
        CharIsWhitespace = False
    Else
        CharIsWhitespace = True
    End If
End Function

Function CharIsLetter(ch As String) As Boolean
    CharIsLetter = (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z")
End Function

' Drops any LaTeX "control word" (a backslash followed by one or more
' letters) that wasn't already turned into a character by the accent/
' ligature table - formatting commands like \textbf, \emph, \section,
' \url, \footnote, etc. Only the command NAME is removed; whatever
' followed it (typically its {argument}, brace-stripped further down) is
' kept - so "\textbf{Bold}" becomes "Bold" instead of leftover, unreadable
' command-name text glued to the content.
Function StripUnknownLatexCommands(s As String) As String
    Dim result As String
    Dim i As Integer
    Dim j As Integer
    Dim ch As String

    result = ""
    i = 1
    Do While i <= Len(s)
        ch = Mid(s, i, 1)
        If ch = "\" Then
            j = i + 1
            Do While j <= Len(s) And CharIsLetter(Mid(s, j, 1))
                j = j + 1
            Loop
            If j > i + 1 Then
                i = j ' drop "\commandname" entirely, keep scanning after it
            Else
                ' Lone backslash, or backslash + a single non-letter (e.g.
                ' \&, \%, an unmatched accent command) - leave it for the
                ' final generic backslash-strip in EscapeXMLSpecialChars.
                result = result & ch
                i = i + 1
            End If
        Else
            result = result & ch
            i = i + 1
        End If
    Loop

    StripUnknownLatexCommands = result
End Function

' Handles the common single-letter LaTeX accent commands and ligatures
' (both braced "{\'e}" and unbraced "\'e" forms). Not exhaustive - unusual
' single-character accent commands (e.g. \H{o}, \k{a}) still just lose
' their backslash below, same as before this fix. Multi-letter commands
' this doesn't recognize are dropped entirely by StripUnknownLatexCommands.
Function DecodeLatexAccents(inputString As String) As String
    Dim q As String
    q = Chr(34)

    Dim baseKeys As Variant
    Dim baseVals As Variant
    baseKeys = Array("\'a", "\'e", "\'i", "\'o", "\'u", "\'y", "\'A", "\'E", "\'I", "\'O", "\'U", "\'n", "\'c", "\'s", "\'z", _
                      "\`a", "\`e", "\`i", "\`o", "\`u", "\`A", "\`E", "\`O", _
                      "\" & q & "a", "\" & q & "e", "\" & q & "i", "\" & q & "o", "\" & q & "u", "\" & q & "A", "\" & q & "O", "\" & q & "U", "\" & q & "y", _
                      "\^a", "\^e", "\^i", "\^o", "\^u", "\^A", "\^E", "\^O", "\^U", _
                      "\~a", "\~n", "\~o", "\~A", "\~N", "\~O", _
                      "\c{c}", "\c{C}", _
                      "\ss", "\ae", "\AE", "\o", "\O", "\l", "\L", "\aa", "\AA")
    baseVals = Array("á", "é", "í", "ó", "ú", "ý", "Á", "É", "Í", "Ó", "Ú", "ń", "ć", "ś", "ź", _
                      "à", "è", "ì", "ò", "ù", "À", "È", "Ò", _
                      "ä", "ë", "ï", "ö", "ü", "Ä", "Ö", "Ü", "ÿ", _
                      "â", "ê", "î", "ô", "û", "Â", "Ê", "Ô", "Û", _
                      "ã", "ñ", "õ", "Ã", "Ñ", "Õ", _
                      "ç", "Ç", _
                      "ß", "æ", "Æ", "ø", "Ø", "ł", "Ł", "å", "Å")

    Dim i As Integer
    Dim result As String
    result = inputString

    For i = LBound(baseKeys) To UBound(baseKeys)
        result = Replace(result, "{" & baseKeys(i) & "}", baseVals(i))
        result = Replace(result, baseKeys(i), baseVals(i))
    Next i

    result = StripUnknownLatexCommands(result)

    ' LaTeX dash convention (checked after the backslash commands above so
    ' it can't interfere with them): "---" is an em dash, "--" an en dash
    ' (e.g. a page range "123--130"). Longest match first, since "---"
    ' contains "--".
    result = Replace(result, "---", ChrW(8212))
    result = Replace(result, "--", ChrW(8211))

    ' Bare (unescaped) "{"/"}" are bibtex case-protection/grouping markup
    ' (e.g. "{IEEE}", "{Science}", or an ex-command's leftover argument
    ' braces once StripUnknownLatexCommands has removed the command name
    ' above) - by convention they're never meant to render as literal
    ' characters. The only way to get an actual literal brace is the
    ' \{ / \} escape (handled above, still carrying its backslash here -
    ' it's resolved to a literal brace by the final backslash-strip in
    ' EscapeXMLSpecialChars). Protect \{ and \} before stripping the bare
    ' braces, then put them back.
    result = Replace(result, "\{", Chr(1))
    result = Replace(result, "\}", Chr(2))
    result = Replace(result, "{", "")
    result = Replace(result, "}", "")
    result = Replace(result, Chr(1), "\{")
    result = Replace(result, Chr(2), "\}")

    DecodeLatexAccents = result
End Function

Function EscapeXMLSpecialChars(inputString As String) As String
    inputString = DecodeLatexAccents(inputString)
    ' LaTeX "~" is a tie/non-breaking-space character (e.g. "Fig.~1"), not
    ' a literal tilde. Any "~" surviving DecodeLatexAccents (which already
    ' consumed the \~a/\~n/... accent commands) is this convention.
    inputString = Replace(inputString, "~", Chr(160))
    inputString = Replace(inputString, "&", "&amp;")
    inputString = Replace(inputString, "<", "&lt;")
    inputString = Replace(inputString, ">", "&gt;")
    inputString = Replace(inputString, """", "&quot;")
    inputString = Replace(inputString, "'", "&apos;")
    inputString = Replace(inputString, "\", "")
    EscapeXMLSpecialChars = inputString
End Function
