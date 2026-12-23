Attribute VB_Name = "UzAlifboWord"
Option Explicit

' ============================================================
' uz-alifbo-office — Microsoft Word VBA Makrosi
' O'RQ-1184 (21.10.2026) — 2027-yil 22-apreldan kuchga kiradi
' Eski (O', G', Sh, Ch) <-> Yangi (Ö, Ğ, Ş, Ç)
' Shrift, jadval, rang va formatlash buzilmaydi.
' ============================================================

Public Sub Eski_dan_Yangiga_Word()
    ConvertWordDocument True
    MsgBox "Hujjat yangi alifboga (Ö, Ğ, Ş, Ç) o‘tkazildi!", vbInformation, "uz-alifbo-office"
End Sub

Public Sub Yangidan_Eskiga_Word()
    ConvertWordDocument False
    MsgBox "Hujjat eski alifboga (Oʻ, Gʻ, Sh, Ch) qaytarildi!", vbInformation, "uz-alifbo-office"
End Sub

Private Sub ConvertWordDocument(ByVal toNew As Boolean)
    Dim rng As Range
    Dim story As Range
    Dim prevScreenUpdating As Boolean

    prevScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    ' Asosiy matn, sarlavha, pastki qism, izohlar va matn qutilarini qamrab oladi
    For Each story In ActiveDocument.StoryRanges
        Set rng = story
        Do While Not rng Is Nothing
            If toNew Then
                ReplaceEskiToYangi rng
            Else
                ReplaceYangiToEski rng
            End If
            Set rng = rng.NextStoryRange
        Loop
    Next story

Cleanup:
    Application.ScreenUpdating = prevScreenUpdating
End Sub

Private Sub ReplaceEskiToYangi(ByVal rng As Range)
    Dim apChars As Variant
    Dim ap As Variant

    ' Hamma uchraydigan apostrof turlari: ', ‘, ’, ʻ, ʼ, `, ′
    apChars = Array("'", ChrW(&H2018), ChrW(&H2019), ChrW(&H2BB), ChrW(&H2BC), "`", ChrW(&H2032))

    For Each ap In apChars
        DoFindReplace rng, "O" & ap, ChrW(&HD6), True    ' O' -> Ö
        DoFindReplace rng, "o" & ap, ChrW(&HF6), True    ' o' -> ö
        DoFindReplace rng, "G" & ap, ChrW(&H11E), True   ' G' -> Ğ
        DoFindReplace rng, "g" & ap, ChrW(&H11F), True   ' g' -> ğ
    Next ap

    ' Sh / Ch (tutuq belgisi bilan ajralgan Is'hoq kabi so'zlarga tegmaydi)
    DoFindReplace rng, "SH", ChrW(&H15E), True           ' SH -> Ş
    DoFindReplace rng, "Sh", ChrW(&H15E), True           ' Sh -> Ş
    DoFindReplace rng, "sh", ChrW(&H15F), True           ' sh -> ş

    DoFindReplace rng, "CH", ChrW(&HC7), True            ' CH -> Ç
    DoFindReplace rng, "Ch", ChrW(&HC7), True            ' Ch -> Ç
    DoFindReplace rng, "ch", ChrW(&HE7), True            ' ch -> ç
End Sub

Private Sub ReplaceYangiToEski(ByVal rng As Range)
    Dim chO As String, chG As String, chS As String, chC As String
    Dim chOS As String, chGS As String, chSS As String, chCS As String
    Dim ap As String

    ap = ChrW(&H2BB) ' Standart o'zbek apostrofi: ʻ
    chO = ChrW(&HD6): chOS = ChrW(&HF6)
    chG = ChrW(&H11E): chGS = ChrW(&H11F)
    chS = ChrW(&H15E): chSS = ChrW(&H15F)
    chC = ChrW(&HC7): chCS = ChrW(&HE7)

    ' Ö/ö va Ğ/ğ
    DoFindReplace rng, chO, "O" & ap, True
    DoFindReplace rng, chOS, "o" & ap, True
    DoFindReplace rng, chG, "G" & ap, True
    DoFindReplace rng, chGS, "g" & ap, True

    ' Ş -> SH (katta harflar orasida bo'lsa) yoki Sh
    SmartReplaceDigraph rng, chS, "SH", "Sh"
    DoFindReplace rng, chSS, "sh", True

    ' Ç -> CH (katta harflar orasida bo'lsa) yoki Ch
    SmartReplaceDigraph rng, chC, "CH", "Ch"
    DoFindReplace rng, chCS, "ch", True
End Sub

Private Sub SmartReplaceDigraph(ByVal rng As Range, ByVal targetChar As String, ByVal allCaps As String, ByVal titleCase As String)
    Dim fRange As Range
    Dim nextCh As String
    Dim prevCh As String
    Dim useAllCaps As Boolean

    Set fRange = rng.Duplicate
    With fRange.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = targetChar
        .MatchCase = True
        .MatchWildcards = False
        .Wrap = wdFindStop
        Do While .Execute
            useAllCaps = False
            If fRange.End < rng.End Then
                nextCh = Mid$(rng.Document.Range(fRange.End, fRange.End + 1).Text, 1, 1)
                If IsUpperLetter(nextCh) Then useAllCaps = True
            End If
            If Not useAllCaps And fRange.Start > rng.Start Then
                prevCh = Mid$(rng.Document.Range(fRange.Start - 1, fRange.Start).Text, 1, 1)
                If IsUpperLetter(prevCh) Then useAllCaps = True
            End If

            fRange.Text = IIf(useAllCaps, allCaps, titleCase)
            fRange.Collapse wdCollapseEnd
        Loop
    End With
End Sub

Private Function IsUpperLetter(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    IsUpperLetter = (c = UCase$(c) And c <> LCase$(c))
End Function

Private Sub DoFindReplace(ByVal rng As Range, ByVal findText As String, ByVal replText As String, ByVal matchCase As Boolean)
    Dim dup As Range
    Set dup = rng.Duplicate
    With dup.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = findText
        .Replacement.Text = replText
        .MatchCase = matchCase
        .MatchWildcards = False
        .MatchWholeWord = False
        .Wrap = wdFindContinue
        .Execute Replace:=wdReplaceAll
    End With
End Sub
