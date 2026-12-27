Attribute VB_Name = "modCorrectParagraph"
Option Explicit

' On Enter, capture the text before the caret, insert the paragraph break immediately, and
' asynchronously apply the LLM correction if that captured text has not changed. Only the part
' that actually changed is written into the document, so formatting outside the edit survives.
' Bound to Enter by scripts/Build-Template.ps1.
'
' TO CHANGE MODEL: set GEMINI_MODEL in config.ini or edit MODEL_NAME below. Set
' GEMINI_REASONING to override the default effort. The provider (endpoint + which config.ini key to use)
' is worked out from the name in ResolveProvider. TO CHANGE PROMPT: set CORRECTION_PROMPT in
' config.ini (the settings page does this), or edit the default in SYSTEM_PROMPT below (and in
' installer/files/Set-Keys.ps1) and, if the prompt expects it, BuildUserMessage / StripTextTags / SplitReply.
'
' Reuses the JSON helpers in modAutocorrect (Anthony's token-based OpenAI version, which is
' kept but no longer bound to a key).

Private Const MODEL_NAME As String = "gemini-3-flash-preview"
Private Const REASONING_DEFAULT As String = "minimal"

Private Const SYSTEM_PROMPT As String = _
    "Fix the typing errors in the text inside <text></text>. " & _
    "Reconstruct garbled words from context, including lost short words and contractions " & _
    "(""let's"", ""I am""). Keep the original wording and minimally correct grammar, if necessary. " & _
    "Do not add or rearrange words. " & _
    "Return the corrected line twice, in exactly this format: <written>...</written><spoken>...</spoken>. " & _
    "In written, copy math expressions, variable names, and symbols character for character: " & _
    "never add spaces, operators, or parentheses to them (A+nd-2x stays A+nd-2x). " & _
    "In spoken, use the same line, but write all math out in words as it should be read aloud: " & _
    "write numbers in math as words, name every operator, and say ""times"" wherever multiplication is implied " & _
    "(2x is ""two times x"", nd is ""n times d"", pi r^2 is ""pi times r squared""). " & _
    "In math, always say ""open parenthesis"" and ""close parenthesis"", with ""times"" between factors " & _
    "((x+1)(y-2) is ""open parenthesis x plus one close parenthesis times open parenthesis y minus two close parenthesis""). " & _
    "Leave everything outside math unchanged, including its parentheses and numbers. " & _
    "If there is no math, spoken is identical to written. " & _
    "Output nothing else."

Private Const MIN_CHARS As Long = 2            ' shorter paragraphs are not sent

Private mPromptedKeys As Object                ' keys typed into the fallback prompt, by config name
Private mCorrectionQueue As Collection
Private mPollScheduled As Boolean
Private Const MAX_HANDLED As Long = 300
Private mHRange(1 To MAX_HANDLED) As Range
Private mHText1(1 To MAX_HANDLED) As String
Private mHText2(1 To MAX_HANDLED) As String
Private mHCount As Long
Private mHNext As Long

Private Const POLL_MACRO_NAME As String = _
    "modCorrectParagraph.PollPendingWork"

Public Sub EnterAndCorrectParagraph()

    Dim paragraphStart As Long
    Dim target As Range
    Dim paragraphText As String
    Dim mode As Long
    Dim model As String

    mode = CurrentMode()
    If mode = MODE_OFF Then
        Selection.TypeParagraph
        ShowModeStatus
        Exit Sub
    End If

    PlayEnterPing

    If Selection.Type <> wdSelectionIP Then
        Selection.TypeParagraph
        ShowModeStatus
        Exit Sub
    End If

    WaitForEscRelease

    paragraphStart = Selection.Paragraphs(1).Range.Start
    paragraphText = ActiveDocument.Range(paragraphStart, Selection.Start).Text

    Selection.TypeParagraph

    Set target = ActiveDocument.Range(paragraphStart, Selection.Start - 1)
    If StrComp(target.Text, paragraphText, vbBinaryCompare) <> 0 Then
        MsgBox "The paragraph changed while Enter was being processed. " & _
            "The text was left unchanged.", vbExclamation, "Autocorrection"
        Exit Sub
    End If

    If Len(Trim$(paragraphText)) >= MIN_CHARS Then
        model = ActiveModel()
        If AlreadyHandled(target) Then
            TraceBegin paragraphText, mode, target.Document
            TraceLine "Result: unchanged since the last pass; skipped"
            TraceEnd
        Else
            QueueCorrection target, paragraphText, mode, model
        End If
    End If

    ShowModeStatus
    If CorrectionQueuePending() Or SpeechRequestPending() Then
        SchedulePendingWorkPoll
    End If

End Sub

Private Sub QueueCorrection(ByVal target As Range, ByVal original As String, _
    ByVal mode As Long, ByVal model As String)

    Dim job As Object
    Dim trace As Object

    If mCorrectionQueue Is Nothing Then Set mCorrectionQueue = New Collection

    Set job = CreateObject("Scripting.Dictionary")
    job.Add "Target", target
    job.Add "Original", original
    job.Add "Mode", mode
    job.Add "Model", model
    Set trace = TraceBegin(original, mode, target.Document)
    job.Add "Trace", trace
    TraceDetach
    mCorrectionQueue.Add job

    If mCorrectionQueue.Count = 1 Then StartNextCorrection

End Sub

Private Sub StartNextCorrection()

    Dim job As Object
    Dim request As Object
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim model As String

    If mCorrectionQueue Is Nothing Then Exit Sub
    If mCorrectionQueue.Count = 0 Then Exit Sub

    Set job = mCorrectionQueue(1)
    If job.Exists("Request") Then Exit Sub

    On Error GoTo Failed
    TraceActivate job("Trace")
    model = CStr(job("Model"))
    Set request = StartCorrectionRequest(CStr(job("Original")), model)
    job.Add "Request", request
    ' gemini sonification code
    ' StartCorrectionHum
    TraceDetach
    Exit Sub

Failed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    ' gemini sonification code
    ' StopCorrectionHum
    ReportApiFailure ProviderName(model), model, errorNumber, errorDescription, _
        0, "Your text was left as typed."
    TraceEnd
    mCorrectionQueue.Remove 1

End Sub

Public Sub SchedulePendingWorkPoll()

    If mPollScheduled Then Exit Sub

    On Error GoTo Failed
    Application.OnTime When:=Now + TimeSerial(0, 0, 1), _
        Name:=POLL_MACRO_NAME
    mPollScheduled = True
    Exit Sub

Failed:
    MsgBox "Could not schedule background correction processing." & vbCrLf & _
        "Error " & CStr(Err.Number) & ": " & Err.Description, _
        vbExclamation, "Autocorrection"

End Sub

Public Sub CancelPendingWork()

    Dim i As Long
    Dim job As Object
    Dim request As Object

    If Not mCorrectionQueue Is Nothing Then
        For i = mCorrectionQueue.Count To 1 Step -1
            Set job = mCorrectionQueue(i)
            TraceActivate job("Trace")
            TraceLine "Result: cancelled with Esc"
            TraceEnd
            If job.Exists("Request") Then
                Set request = job("Request")
                On Error Resume Next
                request.Abort
                On Error GoTo 0
            End If
        Next i
        Set mCorrectionQueue = New Collection
    End If

    ' gemini sonification code
    ' StopCorrectionHum
    StopSpeech

End Sub

Public Sub PollPendingWork()

    Dim job As Object
    Dim request As Object
    Dim target As Range
    Dim original As String
    Dim fixed As String
    Dim spoken As String
    Dim speechPending As Boolean
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim stage As String
    Dim model As String
    Dim speechQueued As Boolean

    mPollScheduled = False
    ClearModeStatus
    speechPending = PollSpeechRequest()

    If Not mCorrectionQueue Is Nothing Then
        If mCorrectionQueue.Count > 0 Then
            Set job = mCorrectionQueue(1)
            If job.Exists("Request") Then
                Set request = job("Request")
                model = CStr(job("Model"))
                TraceActivate job("Trace")
                On Error GoTo RequestFailed
                If request.WaitForResponse(0) Then
                    ' gemini sonification code
                    ' StopCorrectionHum
                    stage = "checking the reply"
                    fixed = ReadCorrectionResponse(request)
                    TraceBlock "Model output " & Format$(Now, "yyyy-mm-dd hh:nn:ss"), fixed
                    SplitReply fixed, spoken
                    Set target = job("Target")
                    original = CStr(job("Original"))

                    If StrComp(target.Text, original, vbBinaryCompare) = 0 Then
                        stage = "applying the correction"
                        If ApplyCorrectionResult(target, original, fixed) Then
                            RememberHandled target, original, fixed
                            If Len(Trim$(spoken)) = 0 Then spoken = fixed
                            If CLng(job("Mode")) = MODE_NARRATE Then speechQueued = SpeakCorrectedText(spoken)
                        End If
                    Else
                        TraceLine "Result: skipped because the paragraph changed"
                        Application.StatusBar = _
                            "Autocorrection skipped: that paragraph changed after Enter."
                    End If

                    If speechQueued Then TraceDetach Else TraceEnd
                    mCorrectionQueue.Remove 1
                    If mCorrectionQueue.Count > 0 Then StartNextCorrection
                Else
                    TraceDetach
                End If
                On Error GoTo 0
            Else
                StartNextCorrection
            End If
        End If
    End If

    If CorrectionQueuePending() Or speechPending Or SpeechRequestPending() Then
        SchedulePendingWorkPoll
    End If
    Exit Sub

RequestFailed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    ' gemini sonification code
    ' StopCorrectionHum
    If stage = "checking the reply" And errorNumber <> ERR_HTTP Then
        ReportEditFailure ProviderName(model), stage, errorNumber, errorDescription
    ElseIf stage = "applying the correction" Then
        ReportEditFailure ProviderName(model), stage, errorNumber, errorDescription
    Else
        ReportApiFailure ProviderName(model), model, errorNumber, errorDescription, _
            0, "Your text was left as typed."
    End If
    TraceEnd
    mCorrectionQueue.Remove 1
    If mCorrectionQueue.Count > 0 Then StartNextCorrection
    On Error GoTo 0
    If CorrectionQueuePending() Or SpeechRequestPending() Then
        SchedulePendingWorkPoll
    End If

End Sub

Private Function CorrectionQueuePending() As Boolean

    If mCorrectionQueue Is Nothing Then Exit Function
    CorrectionQueuePending = mCorrectionQueue.Count > 0

End Function

Private Function ApplyCorrectionResult(ByVal target As Range, _
    ByVal original As String, ByRef fixed As String) As Boolean

    Dim lead As String
    Dim trail As String
    Dim targetStart As Long
    Dim verified As Range

    fixed = StripTextTags(fixed)
    lead = Left$(original, Len(original) - Len(LTrim$(original)))
    trail = Right$(original, Len(original) - Len(RTrim$(original)))
    fixed = lead & Trim$(fixed) & trail

    If StrComp(fixed, original, vbBinaryCompare) = 0 Then
        TraceLine "Result: no change needed"
        Application.StatusBar = "Autocorrection found no changes for that paragraph."
        ApplyCorrectionResult = True
        Exit Function
    End If
    If Not ReplyIsUsable(original, fixed) Then
        TraceLine "Result: rejected because the reply was empty or had several lines"
        Application.StatusBar = "Autocorrection reply was rejected; the paragraph was left unchanged."
        MsgBox ActiveModel() & "'s reply was empty or had several lines, so it was not applied.", _
            vbExclamation, "Autocorrection"
        Exit Function
    End If

    targetStart = target.Start
    ApplyDiff target, original, fixed
    Set verified = target.Document.Range(targetStart, targetStart + Len(fixed))
    If StrComp(verified.Text, fixed, vbBinaryCompare) <> 0 Then
        Err.Raise vbObjectError + 2003, "ApplyCorrectionResult", _
            "Word did not retain the corrected paragraph text."
    End If

    Application.ScreenRefresh
    TraceLine "Result: correction applied"
    Application.StatusBar = "Autocorrection applied to the completed paragraph."
    ApplyCorrectionResult = True

End Function

Private Function AlreadyHandled(ByVal target As Range) As Boolean
    Dim i As Long
    i = FindHandled(target)
    If i = 0 Then Exit Function
    AlreadyHandled = (StrComp(target.Text, mHText1(i), vbBinaryCompare) = 0) Or _
        (StrComp(target.Text, mHText2(i), vbBinaryCompare) = 0)
End Function

Private Sub RememberHandled(ByVal target As Range, ByVal before As String, ByVal after As String)
    Dim i As Long
    i = FindHandled(target)
    If i = 0 Then
        mHNext = mHNext + 1
        If mHNext > MAX_HANDLED Then mHNext = 1
        If mHCount < mHNext Then mHCount = mHNext
        i = mHNext
    End If
    Set mHRange(i) = target.Duplicate
    mHText1(i) = before
    mHText2(i) = after
End Sub

Private Function FindHandled(ByVal target As Range) As Long
    Dim i As Long
    For i = 1 To mHCount
        If Not mHRange(i) Is Nothing Then
            If SameSpot(mHRange(i), target) Then
                FindHandled = i
                Exit Function
            End If
        End If
    Next i
End Function

Private Function SameSpot(ByVal remembered As Range, ByVal target As Range) As Boolean
    On Error GoTo Gone
    If remembered.Document Is target.Document Then SameSpot = (remembered.Start = target.Start)
Gone:
End Function

' What the user message looks like. Keep in step with SYSTEM_PROMPT.
Private Function BuildUserMessage(ByVal paragraphText As String) As String
    BuildUserMessage = "<text>" & paragraphText & "</text>"
End Function

' If the model echoes the <text></text> wrapper back, drop it.
Private Function StripTextTags(ByVal s As String) As String

    Dim t As String

    t = Trim$(s)
    If LCase$(Left$(t, 6)) = "<text>" And LCase$(Right$(t, 7)) = "</text>" Then
        t = Mid$(t, 7, Len(t) - 13)
    End If
    StripTextTags = t

End Function

' The prompt asks for <written>...</written><spoken>...</spoken>: written goes into the document, spoken
' (math in words) only to the speech provider. A reply without these tags, as from a custom prompt that
' asks for one line, is left whole and spoken stays empty, so the caller speaks the written text. If the
' tags are there but the written part cannot be read, reply becomes empty and is rejected, so tags never
' end up in the document.
Private Sub SplitReply(ByRef reply As String, ByRef spoken As String)

    Dim whole As String

    whole = reply
    spoken = ""
    If InStr(1, whole, "<written>", vbTextCompare) = 0 And _
        InStr(1, whole, "<spoken>", vbTextCompare) = 0 Then Exit Sub

    reply = TagText(whole, "written")
    spoken = TagText(whole, "spoken")

End Sub

' The text between <tag> and </tag>, without surrounding spaces and line breaks; "" if either is missing.
Private Function TagText(ByVal s As String, ByVal tag As String) As String

    Dim startAt As Long
    Dim endAt As Long
    Dim t As String

    startAt = InStr(1, s, "<" & tag & ">", vbTextCompare)
    If startAt = 0 Then Exit Function
    startAt = startAt + Len(tag) + 2
    endAt = InStr(startAt, s, "</" & tag & ">", vbTextCompare)
    If endAt = 0 Then Exit Function

    t = Mid$(s, startAt, endAt - startAt)
    Do While Len(t) > 0 And InStr(" " & vbCr & vbLf & vbTab, Left$(t, 1)) > 0
        t = Mid$(t, 2)
    Loop
    Do While Len(t) > 0 And InStr(" " & vbCr & vbLf & vbTab, Right$(t, 1)) > 0
        t = Left$(t, Len(t) - 1)
    Loop
    TagText = t

End Function

' False for a reply that would erase the paragraph or split it into several. How much the text changed
' is deliberately not checked.
Private Function ReplyIsUsable(ByVal original As String, ByVal fixed As String) As Boolean

    If Len(Trim$(fixed)) = 0 Then Exit Function

    ' A single-paragraph input should come back as a single paragraph.
    If InStr(original, vbCr) = 0 And InStr(original, vbLf) = 0 Then
        If InStr(fixed, vbCr) > 0 Or InStr(fixed, vbLf) > 0 Then Exit Function
    End If

    ReplyIsUsable = True

End Function

' Rewrites only the span between the common start and common end of the two strings.
Private Sub ApplyDiff(ByVal target As Range, ByVal original As String, ByVal fixed As String)

    Dim n As Long
    Dim m As Long
    Dim prefixLen As Long
    Dim suffixLen As Long
    Dim edit As Range

    n = Len(original)
    m = Len(fixed)

    ' String offsets only map onto document positions when every character is plain text.
    ' With fields, shapes, etc. in the paragraph, fall back to replacing the whole range.
    If target.End - target.Start <> n Then
        target.Text = fixed
        Exit Sub
    End If

    Do While prefixLen < n And prefixLen < m
        If Mid$(original, prefixLen + 1, 1) <> Mid$(fixed, prefixLen + 1, 1) Then Exit Do
        prefixLen = prefixLen + 1
    Loop

    Do While suffixLen < n - prefixLen And suffixLen < m - prefixLen
        If Mid$(original, n - suffixLen, 1) <> Mid$(fixed, m - suffixLen, 1) Then Exit Do
        suffixLen = suffixLen + 1
    Loop

    Set edit = target.Duplicate
    edit.SetRange target.Start + prefixLen, target.End - suffixLen
    edit.Text = Mid$(fixed, prefixLen + 1, m - prefixLen - suffixLen)

End Sub

' ---------------------------------------------------------------------------------------------
' Provider handling. Every provider here speaks the OpenAI chat-completions format, so only the
' endpoint and the config.ini key name differ. To add a provider, add a branch below, give it a
' key name, and add the same key to installer\files\Install.ps1 and Test-Keys.ps1.
' ---------------------------------------------------------------------------------------------

Private Sub ResolveProvider(ByVal model As String, ByRef url As String, ByRef keyName As String)

    Dim m As String

    m = LCase$(model)
    If Left$(m, 6) = "gemini" Or Left$(m, 5) = "gemma" Then
        url = "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions"
        keyName = "GEMINI_API_KEY"
    Else                                   ' gpt-*, o1/o3/o4-*, etc.
        url = "https://api.openai.com/v1/chat/completions"
        keyName = "OPENAI_API_KEY"
    End If

End Sub

' config.ini first (written by the installer; re-read each call so a changed key applies at once),
' otherwise ask once per Word session.
Private Function GetApiKey(ByVal keyName As String) As String

    Dim k As String

    k = ConfigValue(keyName)
    If Len(k) > 0 Then
        GetApiKey = k
        Exit Function
    End If

    If mPromptedKeys Is Nothing Then Set mPromptedKeys = CreateObject("Scripting.Dictionary")
    If Not mPromptedKeys.Exists(keyName) Then
        mPromptedKeys(keyName) = InputBox("Enter your API key (" & keyName & "). It is kept in memory " & _
            "only until Word closes.", "API key")
    End If
    GetApiKey = mPromptedKeys(keyName)

End Function

' The saved setting overrides the default without requiring Word to restart.
Private Function ActiveModel() As String

    ActiveModel = ConfigValue("GEMINI_MODEL", MODEL_NAME)

End Function

Private Function ActivePrompt() As String

    ActivePrompt = ConfigValue("CORRECTION_PROMPT", SYSTEM_PROMPT)

End Function

' Sends model and messages, plus reasoning_effort for Gemini. Options such as temperature and max_tokens are rejected or
' behave differently on some models, so leaving them out keeps the model name freely swappable.
Private Function StartCorrectionRequest(ByVal paragraphText As String, _
    ByVal model As String) As Object

    Dim apiUrl As String
    Dim keyName As String
    Dim apiKey As String
    Dim requestBody As String
    Dim request As Object
    Dim reasoning As String

    ResolveProvider model, apiUrl, keyName
    apiKey = GetApiKey(keyName)
    If Len(apiKey) = 0 Then
        Err.Raise ERR_NO_KEY, "StartCorrectionRequest", _
            "No API key is saved (" & keyName & ")."
    End If

    If Left$(LCase$(model), 6) = "gemini" Then
        reasoning = """reasoning_effort"":""" & _
            JsonEscape(ConfigValue("GEMINI_REASONING", REASONING_DEFAULT)) & ""","
    End If

    requestBody = "{""model"":""" & JsonEscape(model) & """," & reasoning & _
        """messages"":[{""role"":""system"",""content"":""" & JsonEscape(ActivePrompt()) & """}," & _
        "{""role"":""user"",""content"":""" & JsonEscape(BuildUserMessage(paragraphText)) & """}]}"

    TraceBlock "LLM request: POST " & apiUrl, requestBody
    Set request = CreateObject("WinHttp.WinHttpRequest.5.1")
    request.Open "POST", apiUrl, True
    request.SetTimeouts 5000, 10000, 20000, 60000
    request.SetRequestHeader "Content-Type", "application/json"
    request.SetRequestHeader "Authorization", "Bearer " & apiKey
    request.Send ToUtf8(requestBody)
    Set StartCorrectionRequest = request

End Function

Private Function ReadCorrectionResponse(ByVal request As Object) As String

    Dim responseBody As String
    Dim choicesPosition As Long

    responseBody = FromUtf8(request.ResponseBody)
    TraceBlock "LLM response: HTTP " & CStr(request.Status), responseBody

    If request.Status < 200 Or request.Status >= 300 Then
        RememberHttp request.Status, responseBody
        Err.Raise ERR_HTTP, "ReadCorrectionResponse", _
            "The API returned HTTP " & CStr(request.Status) & "." & vbCrLf & Left$(responseBody, 1000)
    End If

    choicesPosition = InStr(1, responseBody, """choices""", vbBinaryCompare)
    If choicesPosition = 0 Then
        Err.Raise vbObjectError + 2002, "ReadCorrectionResponse", _
            "The response did not contain a choices array."
    End If

    ReadCorrectionResponse = JsonStringProperty(responseBody, "content", choicesPosition)

End Function

Private Function ToUtf8(ByVal s As String) As Variant

    With CreateObject("ADODB.Stream")
        .Type = 2                 ' text
        .Charset = "utf-8"
        .Open
        .WriteText s
        .Position = 0
        .Type = 1                 ' binary
        .Position = 3             ' skip the 3-byte UTF-8 BOM the stream writes
        ToUtf8 = .Read
        .Close
    End With

End Function

Private Function FromUtf8(ByVal bytes As Variant) As String

    With CreateObject("ADODB.Stream")
        .Type = 1                 ' binary
        .Open
        .Write bytes
        .Position = 0
        .Type = 2                 ' text
        .Charset = "utf-8"
        FromUtf8 = .ReadText
        .Close
    End With

End Function
