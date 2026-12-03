Attribute VB_Name = "modCorrectionText"
Option Explicit

Private Const MAX_CHANGE_RATIO As Double = 0.3
Private Const MAX_CHANGE_SLACK As Long = 10

' Remove an echoed input wrapper and restore spacing the model may have omitted.
Public Function NormalizeCorrectionReply(ByVal original As String, ByVal reply As String) As String

    Dim cleaned As String
    Dim leadingSpaces As String
    Dim trailingSpaces As String

    cleaned = Trim$(reply)
    If LCase$(Left$(cleaned, 6)) = "<text>" And LCase$(Right$(cleaned, 7)) = "</text>" Then
        cleaned = Mid$(cleaned, 7, Len(cleaned) - 13)
    End If

    leadingSpaces = Left$(original, Len(original) - Len(LTrim$(original)))
    trailingSpaces = Right$(original, Len(original) - Len(RTrim$(original)))
    NormalizeCorrectionReply = leadingSpaces & Trim$(cleaned) & trailingSpaces

End Function

' Reject empty, unexpectedly multiline, or implausibly large model rewrites.
Public Function CorrectionReplyLooksSane(ByVal original As String, ByVal fixed As String) As Boolean

    Dim allowed As Double

    If Len(Trim$(fixed)) = 0 Then Exit Function

    If InStr(original, vbCr) = 0 And InStr(original, vbLf) = 0 Then
        If InStr(fixed, vbCr) > 0 Or InStr(fixed, vbLf) > 0 Then Exit Function
    End If

    allowed = MAX_CHANGE_RATIO * Len(original) + MAX_CHANGE_SLACK
    If Abs(Len(fixed) - Len(original)) > allowed Then Exit Function

    CorrectionReplyLooksSane = True

End Function

' Return the common prefix and suffix lengths for a minimal document replacement.
Public Sub GetCorrectionDiffBounds(ByVal original As String, ByVal fixed As String, _
    ByRef prefixLen As Long, ByRef suffixLen As Long)

    Dim originalLen As Long
    Dim fixedLen As Long

    prefixLen = 0
    suffixLen = 0
    originalLen = Len(original)
    fixedLen = Len(fixed)

    Do While prefixLen < originalLen And prefixLen < fixedLen
        If Mid$(original, prefixLen + 1, 1) <> Mid$(fixed, prefixLen + 1, 1) Then Exit Do
        prefixLen = prefixLen + 1
    Loop

    Do While suffixLen < originalLen - prefixLen And suffixLen < fixedLen - prefixLen
        If Mid$(original, originalLen - suffixLen, 1) <> Mid$(fixed, fixedLen - suffixLen, 1) Then Exit Do
        suffixLen = suffixLen + 1
    Loop

End Sub
