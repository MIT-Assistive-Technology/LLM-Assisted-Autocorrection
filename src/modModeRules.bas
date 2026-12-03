Attribute VB_Name = "modModeRules"
Option Explicit

Public Const MODE_OFF As Long = 0
Public Const MODE_AUTOCORRECT As Long = 1
Public Const MODE_NARRATE As Long = 2

' Resolve a saved mode against the features available in this session.
Public Function EffectiveAutomationMode(ByVal selectedMode As Long, _
    ByVal hasCorrectionKey As Boolean, ByVal hasSpeechConfig As Boolean) As Long

    Select Case selectedMode
        Case MODE_OFF, MODE_AUTOCORRECT, MODE_NARRATE
            EffectiveAutomationMode = selectedMode
        Case Else
            EffectiveAutomationMode = MODE_OFF
            Exit Function
    End Select

    If EffectiveAutomationMode = MODE_NARRATE And Not hasSpeechConfig Then
        EffectiveAutomationMode = MODE_AUTOCORRECT
    End If
    If EffectiveAutomationMode <> MODE_OFF And Not hasCorrectionKey Then
        EffectiveAutomationMode = MODE_OFF
    End If

End Function

' Return the next available mode without reading config or performing UI/audio effects.
Public Function NextAutomationMode(ByVal selectedMode As Long, _
    ByVal hasCorrectionKey As Boolean, ByVal hasSpeechConfig As Boolean) As Long

    If Not hasCorrectionKey Then
        NextAutomationMode = MODE_OFF
        Exit Function
    End If

    Select Case EffectiveAutomationMode(selectedMode, hasCorrectionKey, hasSpeechConfig)
        Case MODE_AUTOCORRECT
            If hasSpeechConfig Then
                NextAutomationMode = MODE_NARRATE
            Else
                NextAutomationMode = MODE_OFF
            End If
        Case MODE_NARRATE
            NextAutomationMode = MODE_OFF
        Case Else
            NextAutomationMode = MODE_AUTOCORRECT
    End Select

End Function
