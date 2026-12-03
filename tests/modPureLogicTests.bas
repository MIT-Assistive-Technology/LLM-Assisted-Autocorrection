Attribute VB_Name = "modPureLogicTests"
Option Explicit

Private mAssertions As Long
Private mFailures As String

Public Function RunPureLogicTests() As String

    mAssertions = 0
    mFailures = ""

    TestCorrectionNormalization
    TestCorrectionValidation
    TestCorrectionDiffBounds
    TestEffectiveModes
    TestModeTransitions

    If Len(mFailures) = 0 Then
        RunPureLogicTests = "PASS: " & CStr(mAssertions) & " assertions"
    Else
        RunPureLogicTests = "FAIL: " & CStr(mAssertions) & " assertions" & vbCrLf & mFailures
    End If

End Function

Private Sub TestCorrectionNormalization()

    AssertText "wrapper and surrounding spacing", _
        "  corrected text  ", NormalizeCorrectionReply("  original text  ", _
        " <text> corrected text </text> ")
    AssertText "wrapper tags are case-insensitive", "fixed", _
        NormalizeCorrectionReply("wrong", "<TEXT>fixed</TEXT>")
    AssertText "unwrapped reply is trimmed", "fixed", _
        NormalizeCorrectionReply("wrong", "  fixed  ")

End Sub

Private Sub TestCorrectionValidation()

    AssertBoolean "empty reply rejected", False, CorrectionReplyLooksSane("text", "")
    AssertBoolean "single-line input rejects line breaks", False, _
        CorrectionReplyLooksSane("short text", "short" & vbCr & "text")
    AssertBoolean "multiline input may remain multiline", True, _
        CorrectionReplyLooksSane("first" & vbCr & "second", "first" & vbCr & "fixed")
    AssertBoolean "maximum permitted length change accepted", True, _
        CorrectionReplyLooksSane(String$(100, "a"), String$(140, "b"))
    AssertBoolean "length change beyond threshold rejected", False, _
        CorrectionReplyLooksSane(String$(100, "a"), String$(141, "b"))

End Sub

Private Sub TestCorrectionDiffBounds()

    AssertDiff "identical strings", "same", "same", 4, 0
    AssertDiff "middle replacement", "abc old xyz", "abc new xyz", 4, 4
    AssertDiff "insertion", "abc", "abXc", 2, 1
    AssertDiff "deletion", "abXc", "abc", 2, 1
    AssertDiff "empty original", "", "new", 0, 0

End Sub

Private Sub TestEffectiveModes()

    AssertLong "narration available", MODE_NARRATE, _
        EffectiveAutomationMode(MODE_NARRATE, True, True)
    AssertLong "missing speech config clamps narration", MODE_AUTOCORRECT, _
        EffectiveAutomationMode(MODE_NARRATE, True, False)
    AssertLong "missing correction key disables all modes", MODE_OFF, _
        EffectiveAutomationMode(MODE_NARRATE, False, True)
    AssertLong "off stays off with credentials", MODE_OFF, _
        EffectiveAutomationMode(MODE_OFF, True, True)
    AssertLong "invalid mode resolves off", MODE_OFF, _
        EffectiveAutomationMode(99, True, True)

End Sub

Private Sub TestModeTransitions()

    AssertLong "correction advances to narration", MODE_NARRATE, _
        NextAutomationMode(MODE_AUTOCORRECT, True, True)
    AssertLong "correction skips narration without speech config", MODE_OFF, _
        NextAutomationMode(MODE_AUTOCORRECT, True, False)
    AssertLong "narration advances to off", MODE_OFF, _
        NextAutomationMode(MODE_NARRATE, True, True)
    AssertLong "off advances to correction", MODE_AUTOCORRECT, _
        NextAutomationMode(MODE_OFF, True, False)
    AssertLong "missing correction key stays off", MODE_OFF, _
        NextAutomationMode(MODE_AUTOCORRECT, False, True)
    AssertLong "unavailable narration is treated as correction before cycling", MODE_OFF, _
        NextAutomationMode(MODE_NARRATE, True, False)

End Sub

Private Sub AssertText(ByVal name As String, ByVal expected As String, ByVal actual As String)

    mAssertions = mAssertions + 1
    If StrComp(expected, actual, vbBinaryCompare) <> 0 Then
        AddFailure name & ": expected [" & expected & "], got [" & actual & "]"
    End If

End Sub

Private Sub AssertLong(ByVal name As String, ByVal expected As Long, ByVal actual As Long)

    mAssertions = mAssertions + 1
    If expected <> actual Then
        AddFailure name & ": expected " & CStr(expected) & ", got " & CStr(actual)
    End If

End Sub

Private Sub AssertBoolean(ByVal name As String, ByVal expected As Boolean, ByVal actual As Boolean)

    mAssertions = mAssertions + 1
    If expected <> actual Then
        AddFailure name & ": expected " & CStr(expected) & ", got " & CStr(actual)
    End If

End Sub

Private Sub AssertDiff(ByVal name As String, ByVal original As String, ByVal fixed As String, _
    ByVal expectedPrefix As Long, ByVal expectedSuffix As Long)

    Dim prefixLen As Long
    Dim suffixLen As Long

    GetCorrectionDiffBounds original, fixed, prefixLen, suffixLen
    AssertLong name & " prefix", expectedPrefix, prefixLen
    AssertLong name & " suffix", expectedSuffix, suffixLen

End Sub

Private Sub AddFailure(ByVal failure As String)

    If Len(mFailures) > 0 Then mFailures = mFailures & vbCrLf
    mFailures = mFailures & failure

End Sub
