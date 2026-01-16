' title-case-headings - A Word VBA macro to title-case all document headings.
' Copyright (C) 2026 Aarre Laakso <aarre.laakso@gmail.com>
'
' This program is free software: you can redistribute it and/or modify
' it under the terms of the GNU General Public License as published by
' the Free Software Foundation, either version 3 of the License, or
' (at your option) any later version.
'
' This program is distributed in the hope that it will be useful,
' but WITHOUT ANY WARRANTY; without even the implied warranty of
' MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
'
' See the GNU General Public License for more details.
' You may obtain a copy at <https://www.gnu.org/licenses/>

Option Explicit

' ============================================================
' USER SETTINGS (edit these first)
' ============================================================

' Known acronyms - forced to ALL CAPS
Private Const ACRONYMS_ALLCAPS As String = _
    "EBRD|IDB|FAO|WFP|IFAD|UNDP|UNICEF|UNCTAD|WDI|WITS|CARICOM|CARDI|IICA|OECD|EU|USA|UK|GDP|LAC|BESS|EV|WTO"

' Known mixed-case abbreviations - preserved exactly as typed here
Private Const ABBREV_MIXEDCASE As String = _
    "AfDB|CoRE|NaCl"

' Lower-camel / brand tokens to preserve exactly as written (explicit allowlist)
Private Const LOWER_CAMEL_KEEP As String = _
    "eBay|iPhone|iPad|iOS|macOS|iCloud|GitHub"

' Genus tokens that should trigger binomial-species lowercasing (ONLY these)
Private Const GENUS_ALLOWLIST As String = _
    "Acer|Canis|Escherichia|Felis|Panthera"

' Debug printing
Private Const DEBUG_PRINT_DIFFS As Boolean = False


' ============================================================
' PUBLIC ENTRY POINT: INTERACTIVE REVIEW + OPTIONAL APPLY
' Starts at the current cursor/selection paragraph and goes to the end.
' ============================================================

Public Sub ChicagoTitleCaseReviewAndOptionallyApply()
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    Dim reviewed As Long, changed As Long
    reviewed = 0: changed = 0

    Debug.Print "---- ChicagoTitleCaseReviewAndOptionallyApply run (from cursor) ----"

    Dim startIndex As Long
    startIndex = GetStartParagraphIndexFromSelection()
    If startIndex < 1 Then startIndex = 1

    Dim i As Long
    For i = startIndex To ActiveDocument.Paragraphs.count
        Dim p As Paragraph
        Set p = ActiveDocument.Paragraphs(i)

        If IsHeadingParagraph(p) Then
            reviewed = reviewed + 1
            If ReviewOneHeading_AskApply(p, reviewed) Then
                changed = changed + 1
            End If
        End If
    Next i

    MsgBox "Done." & vbCrLf & _
           "Headings reviewed: " & reviewed & vbCrLf & _
           "Headings changed: " & changed, vbInformation, "Title Case Review"
End Sub

Private Function GetStartParagraphIndexFromSelection() As Long
    On Error GoTo Fail

    Dim doc As Document
    Set doc = ActiveDocument

    Dim pos As Long
    pos = Selection.Range.Start

    ' Count paragraphs from start of doc up to the cursor position.
    ' This returns the paragraph number (1-based).
    Dim n As Long
    n = doc.Range(0, pos).Paragraphs.count
    If n < 1 Then n = 1
    If n > doc.Paragraphs.count Then n = doc.Paragraphs.count

    GetStartParagraphIndexFromSelection = n
    Exit Function

Fail:
    GetStartParagraphIndexFromSelection = 1
End Function



' ============================================================
' REVIEW UI (Yes=apply / No=skip / Cancel=stop)
' Returns True iff a change was applied.
' ============================================================

Private Function ReviewOneHeading_AskApply(ByVal p As Paragraph, ByVal headingNumber As Long) As Boolean
    On Error GoTo Fail

    Dim rng As Range
    Set rng = p.Range.Duplicate

    ' Exclude paragraph mark
    If rng.End > rng.Start Then
        If Right$(rng.text, 1) = vbCr Or Right$(rng.text, 1) = ChrW$(13) Then
            rng.End = rng.End - 1
        End If
    End If
    If Len(rng.text) = 0 Then
        ReviewOneHeading_AskApply = False
        Exit Function
    End If

    Dim original As String
    original = rng.text

    Dim desired As String
    desired = BuildDesiredHeadingText_Regex(original)

    If DEBUG_PRINT_DIFFS And desired <> original Then
        Debug.Print "ORIGINAL: " & original
        Debug.Print "DESIRED : " & desired
    End If

    ' Show it in context
    rng.Select
    DoEvents

    Dim styleName As String
    styleName = "(unknown style)"
    On Error Resume Next
    styleName = p.Range.Style.NameLocal
    On Error GoTo Fail

    Dim resp As VbMsgBoxResult

    If desired = original Then
        resp = MsgBox( _
            "Heading " & headingNumber & " (" & styleName & ") appears OK:" & vbCrLf & vbCrLf & _
            original & vbCrLf & vbCrLf & _
            "OK = next heading" & vbCrLf & _
            "Cancel = stop", _
            vbOKCancel + vbInformation, _
            "Title Case Review" _
        )
        If resp = vbCancel Then End
        ReviewOneHeading_AskApply = False
        Exit Function
    End If

    ' Not OK: ask to apply or skip, but always continue unless Cancel
    resp = MsgBox( _
        "Heading " & headingNumber & " (" & styleName & ") proposed change:" & vbCrLf & vbCrLf & _
        "CURRENT:  " & original & vbCrLf & vbCrLf & _
        "PROPOSED: " & desired & vbCrLf & vbCrLf & _
        "Yes = apply change" & vbCrLf & _
        "No  = skip" & vbCrLf & _
        "Cancel = stop", _
        vbYesNoCancel + vbExclamation, _
        "Title Case Review — Apply?" _
    )

    If resp = vbCancel Then End

    If resp = vbYes Then
        ' Apply WHOLE heading replacement (most robust)
        rng.text = desired
        ReviewOneHeading_AskApply = True
    Else
        ReviewOneHeading_AskApply = False
    End If

    Exit Function

Fail:
    MsgBox "Error while reviewing/applying a heading. Stopping." & vbCrLf & _
           "Heading text (partial): " & Left$(p.Range.text, 120), vbCritical, "Title Case Review"
    End
End Function


' ============================================================
' HEADING DETECTION
' ============================================================

Private Function IsHeadingParagraph(ByVal p As Paragraph) As Boolean
    On Error GoTo Fail

    If IsBuiltInHeadingStyle(p) Then
        IsHeadingParagraph = True
        Exit Function
    End If

    If p.OutlineLevel >= wdOutlineLevel1 And p.OutlineLevel <= wdOutlineLevel9 Then
        IsHeadingParagraph = True
        Exit Function
    End If

    Dim st As Style
    Set st = p.Range.Style

    Dim nm As String
    nm = st.NameLocal

    If InStr(1, nm, "heading", vbTextCompare) > 0 Then
        IsHeadingParagraph = True
        Exit Function
    End If

    IsHeadingParagraph = False
    Exit Function

Fail:
    IsHeadingParagraph = False
End Function

Private Function IsBuiltInHeadingStyle(ByVal p As Paragraph) As Boolean
    On Error GoTo SafeFalse

    Dim st As Style
    Set st = p.Range.Style

    Select Case st
        Case ActiveDocument.Styles(wdStyleHeading1), _
             ActiveDocument.Styles(wdStyleHeading2), _
             ActiveDocument.Styles(wdStyleHeading3), _
             ActiveDocument.Styles(wdStyleHeading4), _
             ActiveDocument.Styles(wdStyleHeading5), _
             ActiveDocument.Styles(wdStyleHeading6), _
             ActiveDocument.Styles(wdStyleHeading7), _
             ActiveDocument.Styles(wdStyleHeading8), _
             ActiveDocument.Styles(wdStyleHeading9)
            IsBuiltInHeadingStyle = True
            Exit Function
    End Select

SafeFalse:
    IsBuiltInHeadingStyle = False
End Function


' ============================================================
' REGEX TOKENIZER + SAFE MOJIBAKE GUARD
' ============================================================

Private Function BuildDesiredHeadingText_Regex(ByVal sIn As String) As String
    Dim s As String
    s = NormalizeMojibake_Safe(sIn) ' only changes if strong mojibake markers exist

    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")

    re.Global = True
    re.IgnoreCase = False
    re.Multiline = False

    ' Word tokens: letters/digits (incl. Latin-1), apostrophe-like chars, hyphen/en dash/em dash.
    ' IMPORTANT: include U+2019 (’), U+2018 (‘), and U+02BC (') so CARICOM’s stays one token.
    re.Pattern = "[A-Za-z0-9À-ÖØ-öø-ÿ'’‘'\-–—]+"

    Dim matches As Object
    Set matches = re.Execute(s)

    If matches.count = 0 Then
        BuildDesiredHeadingText_Regex = s
        Exit Function
    End If

    Dim totalWords As Long
    totalWords = matches.count

    Dim out As String
    out = ""

    Dim lastPos As Long
    lastPos = 1

    Dim i As Long
    Dim wordIndex As Long
    wordIndex = 0

    Dim prevWord As String
    prevWord = vbNullString

    For i = 0 To matches.count - 1
        Dim m As Object
        Set m = matches.item(i)

        Dim start1 As Long, len1 As Long
        start1 = m.FirstIndex + 1   ' 0-based -> 1-based
        len1 = m.Length

        Dim delim As String
        delim = ""

        ' Append delimiter text between tokens (punctuation/spaces/etc.)
        If start1 > lastPos Then
            delim = Mid$(s, lastPos, start1 - lastPos)
            out = out & delim
        End If

        wordIndex = wordIndex + 1

        Dim w As String
        w = Mid$(s, start1, len1)

        ' If a possessive/plural got split into delimiter + "s", force lowercase s.
        ' (e.g., CARICOM’ + s)
        If (w = "s" Or w = "S") And Len(delim) > 0 Then
            Dim lastDelimChar As String
            lastDelimChar = Right$(delim, 1)
            If IsApostropheLike(lastDelimChar) Then
                out = out & "s"
                prevWord = w
                lastPos = start1 + len1
                GoTo ContinueNext
            End If
        End If

        out = out & ChicagoDesiredWord(w, wordIndex, totalWords, prevWord)
        prevWord = w
        lastPos = start1 + len1

ContinueNext:
    Next i

    ' Append any trailing text after the last token
    If lastPos <= Len(s) Then
        out = out & Mid$(s, lastPos)
    End If

    BuildDesiredHeadingText_Regex = out
End Function


Private Function NormalizeMojibake_Safe(ByVal s As String) As String
    ' Preserve punctuation exactly unless we see strong evidence of mojibake.
    If InStr(1, s, "â€", vbBinaryCompare) = 0 And InStr(1, s, "Ã", vbBinaryCompare) = 0 Then
        NormalizeMojibake_Safe = s
        Exit Function
    End If

    Dim t As String
    t = s

    ' Exact mojibake sequences for punctuation
    t = Replace(t, "â€”", "—")
    t = Replace(t, "â€“", "–")
    t = Replace(t, "â€˜", "‘")
    t = Replace(t, "â€™", "’")
    t = Replace(t, "â€œ", "“")
    t = Replace(t, "â€?", "”")
    t = Replace(t, "â€¦", "…")

    ' Common accented-letter sequences (exact)
    t = Replace(t, "Ã£", "ã")
    t = Replace(t, "Ã¡", "á")
    t = Replace(t, "Ã¢", "â")
    t = Replace(t, "Ã¤", "ä")
    t = Replace(t, "Ã©", "é")
    t = Replace(t, "Ã¨", "è")
    t = Replace(t, "Ãª", "ê")
    t = Replace(t, "Ã«", "ë")
    t = Replace(t, "Ã­", "í")
    t = Replace(t, "Ã¬", "ì")
    t = Replace(t, "Ã®", "î")
    t = Replace(t, "Ã¯", "ï")
    t = Replace(t, "Ã³", "ó")
    t = Replace(t, "Ã²", "ò")
    t = Replace(t, "Ã´", "ô")
    t = Replace(t, "Ã¶", "ö")
    t = Replace(t, "Ãº", "ú")
    t = Replace(t, "Ã¹", "ù")
    t = Replace(t, "Ã»", "û")
    t = Replace(t, "Ã¼", "ü")
    t = Replace(t, "Ã±", "ñ")
    t = Replace(t, "Ã§", "ç")

    t = Replace(t, "Ã‰", "É")
    t = Replace(t, "Ã“", "Ó")
    t = Replace(t, "Ãš", "Ú")
    t = Replace(t, "Ã„", "Ä")
    t = Replace(t, "Ã–", "Ö")
    t = Replace(t, "Ãœ", "Ü")
    t = Replace(t, "Ã‘", "Ñ")
    t = Replace(t, "Ã‡", "Ç")

    NormalizeMojibake_Safe = t
End Function


' ============================================================
' CHICAGO TITLE CASE LOGIC
' ============================================================

Private Function ChicagoDesiredWord(ByVal w As String, ByVal idx As Long, ByVal totalWords As Long, ByVal prevWord As String) As String
    Dim lw As String
    lw = LCase$(w)

    If IsLowerCamelException(w) Then
        ChicagoDesiredWord = w
        Exit Function
    End If

    Dim canonMixed As String
    canonMixed = CanonicalMixedAbbrev(w)
    If Len(canonMixed) > 0 Then
        ChicagoDesiredWord = canonMixed
        Exit Function
    End If

    ' Preserve abbrevs with periods (No., U.S., etc.)
    If InStr(1, w, ".", vbBinaryCompare) > 0 Then
        ChicagoDesiredWord = w
        Exit Function
    End If

    Dim canonAcr As String
    canonAcr = CanonicalAllCapsAcronym(w)
    If Len(canonAcr) > 0 Then
        ChicagoDesiredWord = canonAcr
        Exit Function
    End If

    If LooksLikeChemicalFormula(w) Then
        ChicagoDesiredWord = w
        Exit Function
    End If

    ' Compounds containing hyphen/en dash/em dash
    If (InStr(1, w, "-", vbBinaryCompare) > 0) Or (InStr(1, w, "—", vbBinaryCompare) > 0) Or (InStr(1, w, "–", vbBinaryCompare) > 0) Then
        ChicagoDesiredWord = TitleCaseCompoundToken(w, idx, totalWords)
        Exit Function
    End If

    ' Species heuristic: ONLY if previous token is a known genus
    If IsGenusToken(prevWord) And (w = LCase$(w)) Then
        ChicagoDesiredWord = lw
        Exit Function
    End If

    If idx = 1 Or idx = totalWords Then
        ChicagoDesiredWord = CapFirstRestLower(w)
        Exit Function
    End If

    ' Minor words
    If lw = "a" Or lw = "an" Or lw = "the" Then
        ChicagoDesiredWord = lw
        Exit Function
    End If

    If lw = "and" Or lw = "but" Or lw = "for" Or lw = "or" Or lw = "nor" Then
        ChicagoDesiredWord = lw
        Exit Function
    End If

    If lw = "to" Then
        ChicagoDesiredWord = "to"
        Exit Function
    End If

    If IsNameParticle(lw) Then
        ChicagoDesiredWord = lw
        Exit Function
    End If

    If IsShortPreposition(lw) Then
        ChicagoDesiredWord = lw
        Exit Function
    End If

    ChicagoDesiredWord = CapFirstRestLower(w)
End Function


' ============================================================
' EXCEPTIONS
' ============================================================

Private Function CanonicalAllCapsAcronym(ByVal w As String) As String
    ' Canonicalize known acronyms to ALL CAPS, but do NOT uppercase a trailing plural/possessive s.
    ' Handles:
    '   CARICOMs
    '   CARICOM's
    '   CARICOM’s   (any apostrophe-like char Word uses)
    ' Also preserves trailing punctuation, e.g. "CARICOM’s,".

    Dim core As String, tailPunct As String
    StripTrailingPunctuation w, core, tailPunct

    Dim base As String, apos As String, hasSuffixS As Boolean
    SplitAcronymSuffixRobust core, base, apos, hasSuffixS

    Dim uBase As String
    uBase = UCase$(base)

    Dim items() As String
    items = Split(ACRONYMS_ALLCAPS, "|")

    Dim i As Long
    For i = LBound(items) To UBound(items)
        If UCase$(items(i)) = uBase Then
            If hasSuffixS Then
                ' Preserve apostrophe char if present, but force the s lowercase
                CanonicalAllCapsAcronym = UCase$(items(i)) & apos & "s" & tailPunct
            Else
                CanonicalAllCapsAcronym = UCase$(items(i)) & tailPunct
            End If
            Exit Function
        End If
    Next i

    CanonicalAllCapsAcronym = vbNullString
End Function

Private Function CanonicalMixedAbbrev(ByVal w As String) As String
    Dim u As String: u = UCase$(w)
    Dim items() As String: items = Split(ABBREV_MIXEDCASE, "|")
    Dim i As Long
    For i = LBound(items) To UBound(items)
        If UCase$(items(i)) = u Then
            CanonicalMixedAbbrev = items(i)
            Exit Function
        End If
    Next i
    CanonicalMixedAbbrev = vbNullString
End Function

Private Function IsLowerCamelException(ByVal w As String) As Boolean
    Dim items() As String
    items = Split(LOWER_CAMEL_KEEP, "|")

    Dim i As Long
    For i = LBound(items) To UBound(items)
        If StrComp(items(i), w, vbBinaryCompare) = 0 Then
            IsLowerCamelException = True
            Exit Function
        End If
    Next i

    IsLowerCamelException = False
End Function

Private Function IsGenusToken(ByVal w As String) As Boolean
    Dim u As String
    u = UCase$(Trim$(w))
    If Len(u) = 0 Then
        IsGenusToken = False
        Exit Function
    End If

    Dim items() As String
    items = Split(GENUS_ALLOWLIST, "|")

    Dim i As Long
    For i = LBound(items) To UBound(items)
        If UCase$(items(i)) = u Then
            IsGenusToken = True
            Exit Function
        End If
    Next i

    IsGenusToken = False
End Function


' ============================================================
' HEURISTICS
' ============================================================

Private Function LooksLikeChemicalFormula(ByVal w As String) As Boolean
    Dim i As Long
    Dim upperCt As Long, lowerCt As Long, digitCt As Long

    If Len(w) < 2 Then
        LooksLikeChemicalFormula = False
        Exit Function
    End If

    If Left$(w, 1) <> UCase$(Left$(w, 1)) Or Left$(w, 1) = LCase$(Left$(w, 1)) Then
        LooksLikeChemicalFormula = False
        Exit Function
    End If

    For i = 1 To Len(w)
        Dim ch As String
        ch = Mid$(w, i, 1)

        Dim code As Long
        code = AscW(ch)

        If code >= 48 And code <= 57 Then
            digitCt = digitCt + 1
        ElseIf ch = UCase$(ch) And ch <> LCase$(ch) Then
            upperCt = upperCt + 1
        ElseIf ch = LCase$(ch) And ch <> UCase$(ch) Then
            lowerCt = lowerCt + 1
        End If
    Next i

    LooksLikeChemicalFormula = (upperCt >= 2 And (lowerCt >= 1 Or digitCt >= 1) And lowerCt <= 3)
End Function

Private Function TitleCaseCompoundToken(ByVal w As String, ByVal idx As Long, ByVal totalWords As Long) As String
    Dim parts() As String, seps() As String
    SplitKeepSeps w, parts, seps

    Dim i As Long
    For i = LBound(parts) To UBound(parts)
        Dim p As String: p = parts(i)
        If Len(p) = 0 Then GoTo NextPart

        Dim canonMixed As String: canonMixed = CanonicalMixedAbbrev(p)
        If Len(canonMixed) > 0 Then parts(i) = canonMixed: GoTo NextPart

        Dim canonAcr As String: canonAcr = CanonicalAllCapsAcronym(p)
        If Len(canonAcr) > 0 Then parts(i) = canonAcr: GoTo NextPart

        If LooksLikeChemicalFormula(p) Or IsLowerCamelException(p) Then
            parts(i) = p
            GoTo NextPart
        End If

        Dim lp As String: lp = LCase$(p)

        Dim prevSep As String
        prevSep = ""
        If i > LBound(parts) Then
            If (i - 1) >= LBound(seps) And (i - 1) <= UBound(seps) Then
                prevSep = seps(i - 1)
            End If
        End If

        Dim treatAsStart As Boolean
        treatAsStart = (prevSep = "—" Or prevSep = "–")

        If (idx = 1 Or idx = totalWords) Or treatAsStart Or i = LBound(parts) Or i = UBound(parts) Then
            parts(i) = CapFirstRestLower(p)
        ElseIf lp = "a" Or lp = "an" Or lp = "the" Or lp = "and" Or lp = "but" Or lp = "for" Or lp = "or" Or lp = "nor" Or lp = "to" Then
            parts(i) = lp
        ElseIf IsNameParticle(lp) Or IsShortPreposition(lp) Then
            parts(i) = lp
        Else
            parts(i) = CapFirstRestLower(p)
        End If

NextPart:
    Next i

    Dim out As String
    out = parts(LBound(parts))

    For i = LBound(seps) To UBound(seps)
        out = out & seps(i) & parts(i + 1)
    Next i

    TitleCaseCompoundToken = out
End Function

Private Sub SplitKeepSeps(ByVal w As String, ByRef parts() As String, ByRef seps() As String)
    Dim cur As String: cur = ""
    Dim partIdx As Long: partIdx = 0
    Dim sepIdx As Long: sepIdx = -1

    ReDim parts(0 To 0)
    ReDim seps(0 To 0)

    Dim i As Long
    For i = 1 To Len(w)
        Dim ch As String: ch = Mid$(w, i, 1)
        If ch = "-" Or ch = "—" Or ch = "–" Then
            parts(partIdx) = cur
            cur = ""

            sepIdx = sepIdx + 1
            If sepIdx = 0 Then
                ReDim seps(0 To 0)
            Else
                ReDim Preserve seps(0 To sepIdx)
            End If
            seps(sepIdx) = ch

            partIdx = partIdx + 1
            ReDim Preserve parts(0 To partIdx)
        Else
            cur = cur & ch
        End If
    Next i

    parts(partIdx) = cur

    If sepIdx = -1 Then
        ReDim seps(0 To 0)
        seps(0) = ""
    End If
End Sub

Private Function CapFirstRestLower(ByVal w As String) As String
    If Len(w) = 0 Then
        CapFirstRestLower = w
    Else
        CapFirstRestLower = UCase$(Left$(w, 1)) & LCase$(Mid$(w, 2))
    End If
End Function

Private Function IsShortPreposition(ByVal lw As String) As Boolean
    If Len(lw) >= 5 Then Exit Function
    Select Case lw
        Case "at", "by", "for", "from", "in", "into", "of", "off", "on", "onto", "out", "over", _
             "past", "than", "till", "up", "upon", "with", "per", "via", "near", "like", "as"
            IsShortPreposition = True
    End Select
End Function

Private Function IsNameParticle(ByVal lw As String) As Boolean
    Select Case lw
        Case "de", "del", "della", "der", "di", "du", "la", "le", "van", "von", "da", "dos", "das"
            IsNameParticle = True
    End Select
End Function


' ============================================================
' ACRONYM SUFFIX/PUNCT HELPERS
' ============================================================

Private Sub StripTrailingPunctuation(ByVal w As String, ByRef core As String, ByRef punct As String)
    core = w
    punct = vbNullString

    Do While Len(core) > 0
        Dim lastCh As String
        lastCh = Right$(core, 1)

        If IsTrailingPunctChar(lastCh) Then
            punct = lastCh & punct
            core = Left$(core, Len(core) - 1)
        Else
            Exit Do
        End If
    Loop
End Sub

Private Function IsTrailingPunctChar(ByVal ch As String) As Boolean
    Select Case ch
        Case ".", ",", ";", ":", "!", "?", ")", "]", "}", """", "”", "’", "»", "…"
            IsTrailingPunctChar = True
        Case Else
            IsTrailingPunctChar = False
    End Select
End Function

Private Sub SplitAcronymSuffixRobust(ByVal w As String, ByRef base As String, ByRef apos As String, ByRef hasSuffixS As Boolean)
    base = w
    apos = vbNullString
    hasSuffixS = False

    Dim n As Long
    n = Len(w)
    If n = 0 Then Exit Sub

    Dim lastCh As String
    lastCh = Right$(w, 1)

    If lastCh <> "s" And lastCh <> "S" Then Exit Sub

    If n >= 2 Then
        Dim prevCh As String
        prevCh = Mid$(w, n - 1, 1)

        If IsApostropheLike(prevCh) Then
            base = Left$(w, n - 2)
            apos = prevCh
            hasSuffixS = True
            Exit Sub
        End If
    End If

    base = Left$(w, n - 1)
    apos = vbNullString
    hasSuffixS = True
End Sub

Private Function IsApostropheLike(ByVal ch As String) As Boolean
    Dim code As Long
    code = AscW(ch)
    IsApostropheLike = (code = 39) Or (code = 8217) Or (code = 8216) Or (code = 700) ' ' ’ ‘ '
End Function


