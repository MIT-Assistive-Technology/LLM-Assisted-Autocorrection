<#
.SYNOPSIS
  The LLM Autocorrect settings page: API keys, voices, Gemini model and reasoning, the correction
  prompt, and trace logging.
  Up and Down move through the settings, Enter edits the selected one, Esc closes. Each change is
  saved to config.ini as soon as it is made and applies right away; Word does not need to be closed.
  A new API key is tested before it is saved.
.NOTES
  Run from the "LLM Autocorrect Settings" desktop shortcut. Test-Keys.ps1 must sit beside this script.
  Standard Windows controls on purpose: screen readers announce every row, field and message.
#>
param(
    [string]$ConfigPath = (Join-Path $env:APPDATA 'LLMAutocorrect\config.ini')
)
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
$title = 'LLM Autocorrect Settings'

# Keep these three in step with SYSTEM_PROMPT, MODEL_NAME and REASONING_DEFAULT in src/modCorrectParagraph.bas.
$defaultPrompt = 'Fix the typing errors in the text inside <text></text>. ' +
    'Reconstruct garbled words from context, including lost short words and contractions ' +
    '("let''s", "I am"). Keep the original wording and minimally correct grammar, if necessary. ' +
    'Do not add or rearrange words. ' +
    'Return the corrected line twice, in exactly this format: <written>...</written><spoken>...</spoken>. ' +
    'In written, copy math expressions, variable names, and symbols character for character: ' +
    'never add spaces, operators, or parentheses to them (A+nd-2x stays A+nd-2x). ' +
    'In spoken, use the same line, but write all math out in words as it should be read aloud: ' +
    'write numbers in math as words, name every operator, and say "times" wherever multiplication is implied ' +
    '(2x is "two times x", nd is "n times d", pi r^2 is "pi times r squared"). ' +
    'In math, always say "open parenthesis" and "close parenthesis", with "times" between factors ' +
    '((x+1)(y-2) is "open parenthesis x plus one close parenthesis times open parenthesis y minus two close parenthesis"). ' +
    'Leave everything outside math unchanged, including its parentheses and numbers. ' +
    'If there is no math, spoken is identical to written. ' +
    'Output nothing else.'
$defaultModel = 'gemini-3-flash-preview'
$defaultEffort = 'minimal'

# Kind: key (hidden, tested before saving), text, or choice. Default: used while the setting is blank.
$settings = @(
    @{ Name = 'CORRECTION_PROMPT';   Label = 'Correction prompt';   Kind = 'text'; Default = $defaultPrompt; Long = $true }
    @{ Name = 'GEMINI_API_KEY';      Label = 'Gemini API key';      Kind = 'key'; Required = $true }
    @{ Name = 'GEMINI_MODEL';        Label = 'Gemini model';        Kind = 'text'; Default = $defaultModel }
    @{ Name = 'GEMINI_REASONING';    Label = 'Gemini reasoning';    Kind = 'choice'; Default = $defaultEffort
       Choices = 'minimal', 'low', 'medium', 'high' }
    @{ Name = 'TTS_PROVIDER';        Label = 'Speech provider';     Kind = 'choice'; Default = 'elevenlabs'
       Choices = 'elevenlabs', 'cartesia' }
    @{ Name = 'ELEVENLABS_API_KEY';  Label = 'ElevenLabs API key';  Kind = 'key' }
    @{ Name = 'ELEVENLABS_VOICE_ID'; Label = 'ElevenLabs voice ID'; Kind = 'text' }
    @{ Name = 'CARTESIA_API_KEY';    Label = 'Cartesia API key';    Kind = 'key' }
    @{ Name = 'CARTESIA_VOICE_ID';   Label = 'Cartesia voice ID';   Kind = 'text' }
    @{ Name = 'TRACE';               Label = 'Trace logging';       Kind = 'choice'; Default = 'on'
       Choices = 'on', 'off' }
)

# --- config.ini ---------------------------------------------------------------------------------

# The Windows ANSI code page, which is what VBA reads. Never UTF-8: a BOM would corrupt the first line.
$ansi = [Text.Encoding]::Default

function Get-Setting($lines, $name) {
    foreach ($l in $lines) {
        $t = $l.Trim()
        if ($t -and -not $t.StartsWith(';') -and -not $t.StartsWith('#')) {
            $p = $t.IndexOf('=')
            if ($p -gt 0 -and $t.Substring(0, $p).Trim() -ieq $name) { return $t.Substring($p + 1).Trim() }
        }
    }
    return ''
}

# Replace the value of an existing line (keeps comments and any settings added by hand); append it if missing.
function Set-Setting($lines, $name, $value) {
    $out = New-Object System.Collections.Generic.List[string]
    $done = $false
    foreach ($l in $lines) {
        $t = $l.Trim()
        $p = $t.IndexOf('=')
        $isSetting = $t -and -not $t.StartsWith(';') -and -not $t.StartsWith('#') -and $p -gt 0
        if ($isSetting -and $t.Substring(0, $p).Trim() -ieq $name) {
            if (-not $done) { $out.Add("$name=$value"); $done = $true }
        } else {
            $out.Add($l)
        }
    }
    if (-not $done) { $out.Add("$name=$value") }
    return $out.ToArray()
}

# Read fresh every time, so a change made by hand while this window is open is not lost.
function Read-Config { return [IO.File]::ReadAllLines($ConfigPath, $ansi) }

function Save-Setting($name, $value) {
    $lines = Set-Setting (Read-Config) $name $value
    $tmp = "$ConfigPath.new"
    try {
        [IO.File]::WriteAllLines($tmp, [string[]]$lines, $ansi)
        Move-Item $tmp $ConfigPath -Force
    } finally {
        Remove-Item $tmp -Force -ErrorAction SilentlyContinue
    }
}

function Get-Current($s) {
    $lines = Read-Config
    $v = Get-Setting $lines $s.Name
    # The name this setting had before TRACE; modTrace.bas still reads it too.
    if (-not $v -and $s.Name -eq 'TRACE') { $v = Get-Setting $lines 'TRACE_COMMANDS' }
    # The same spellings of "off" that modTrace.bas accepts.
    if ($v -and $s.Name -eq 'TRACE') { $v = $(if ($v -in 'off', 'false', 'no', '0') { 'off' } else { 'on' }) }
    return $v
}

# config.ini holds one line per setting, and pasted text often has curly quotes and long dashes.
function Format-Value($v) {
    $v = $v -replace '[\u2018\u2019]', "'" -replace '[\u201C\u201D]', '"' -replace '[\u2013\u2014]', '-'
    return ($v -replace '\s+', ' ').Trim()
}

# Tests one key by itself. Returns '' if it works, otherwise what went wrong.
function Test-Key($name, $value) {
    $tmp = "$ConfigPath.test"
    try {
        [IO.File]::WriteAllLines($tmp, [string[]]@("$name=$value"), $ansi)
        $out = & (Join-Path $PSScriptRoot 'Test-Keys.ps1') -ConfigPath $tmp 6>&1 | Out-String
        if ($LASTEXITCODE -eq 0) { return '' }
        return ($out -replace '\[FAIL\]', '').Trim()
    } finally {
        Remove-Item $tmp -Force -ErrorAction SilentlyContinue
    }
}

# --- Windows ------------------------------------------------------------------------------------

$font = [Drawing.SystemFonts]::MessageBoxFont     # the standard Windows size

function Show-Message($text, $icon = 'Information', $buttons = 'OK', $default = 'Button1') {
    return [Windows.Forms.MessageBox]::Show($text, $title, $buttons, $icon, $default)
}

function New-Window($text, $width, $height) {
    $f = New-Object Windows.Forms.Form
    $f.Text = $text
    $f.Font = $font
    $f.AutoScaleMode = 'None'
    $f.ClientSize = New-Object Drawing.Size($width, $height)
    $f.FormBorderStyle = 'FixedDialog'
    $f.MaximizeBox = $false
    $f.MinimizeBox = $false
    return $f
}

function Add-Control($form, $type, $text, $x, $y, $w, $h) {
    $c = New-Object "Windows.Forms.$type"
    $c.Text = $text
    $c.SetBounds($x, $y, $w, $h)
    $form.Controls.Add($c)
    return $c
}

function Get-Row($s) {
    $v = Get-Current $s
    if ($s.Kind -eq 'key') {
        if (-not $v) { $shown = '(not set)' }
        elseif ($v.Length -le 8) { $shown = '*****' }
        else { $shown = '*****' + $v.Substring($v.Length - 4) }
    } elseif ($s.Long) {
        if ($v -and $v -cne $s.Default) { $shown = 'custom: ' + $v } else { $shown = 'default: ' + $s.Default }
        if ($shown.Length -gt 60) { $shown = $shown.Substring(0, 57) + '...' }
    } elseif ($v) { $shown = $v }
    elseif ($s.Default) { $shown = "$($s.Default) (default)" }
    else { $shown = '(not set)' }
    return "$($s.Label): $shown"
}

# Asks for a new value. Returns $null if cancelled; '' means "use the default" or "remove".
function Show-Editor($s) {
    $current = Get-Current $s
    $boxHeight = $(if ($s.Long) { 130 } elseif ($s.Kind -eq 'choice') { 68 } else { 23 })

    $f = New-Window $s.Label 440 ($boxHeight + 60)
    $f.StartPosition = 'CenterParent'
    $f.ShowInTaskbar = $false
    try {
        if ($s.Kind -eq 'choice') {
            $box = Add-Control $f 'ListBox' '' 12 12 416 $boxHeight
            foreach ($c in $s.Choices) { [void]$box.Items.Add($c) }
            $selected = $(if ($current) { $current } else { $s.Default })
            $box.SelectedIndex = [Math]::Max(0, [Array]::IndexOf([string[]]$s.Choices, $selected.ToLower()))
        } else {
            $box = Add-Control $f 'TextBox' '' 12 12 416 $boxHeight
            $box.MaxLength = 8000
            if ($s.Long) { $box.Multiline = $true; $box.ScrollBars = 'Vertical'; $box.SetBounds(12, 12, 416, $boxHeight) }
            if ($s.Kind -eq 'key') { $box.UseSystemPasswordChar = $true }
            else { $box.Text = $(if ($current) { $current } else { [string]$s.Default }) }
        }
        $box.AccessibleName = $s.Label

        $y = $boxHeight + 24
        $save = Add-Control $f 'Button' '&Save' 266 $y 78 26
        $save.DialogResult = 'OK'
        $cancel = Add-Control $f 'Button' 'Cancel' 350 $y 78 26
        $cancel.DialogResult = 'Cancel'
        $f.AcceptButton = $save
        $f.CancelButton = $cancel
        if (-not $s.Required) {
            $reset = Add-Control $f 'Button' $(if ($s.Default) { 'Use &default' } else { '&Remove' }) 12 $y 90 26
            $reset.DialogResult = 'Retry'
        }
        $f.ActiveControl = $box

        $answer = $f.ShowDialog($form)
        if ($answer -eq 'Retry') { return '' }
        if ($answer -ne 'OK') { return $null }
        $value = Format-Value $(if ($s.Kind -eq 'choice') { [string]$box.SelectedItem } else { $box.Text })
        if ($s.Kind -eq 'key' -and -not $value) { return $null }
        return $value
    } finally {
        $f.Dispose()
    }
}

function Edit-Selected {
    $i = $list.SelectedIndex
    if ($i -lt 0) { return }
    $s = $settings[$i]

    $value = Show-Editor $s
    $status.Text = ''
    if ($null -eq $value) { return }
    if ($value -ceq $s.Default) { $value = '' }     # so a better default in a later version is picked up
    # The older TRACE_COMMANDS would win over a blank TRACE, so trace logging is always written out.
    if ($s.Name -eq 'TRACE' -and -not $value) { $value = $s.Default }

    if ($ansi.GetString($ansi.GetBytes($value)) -cne $value) {
        [void](Show-Message 'That contains a character that cannot be saved, such as an emoji. Nothing was changed.' 'Warning')
        return
    }

    if ($s.Kind -eq 'key' -and $value) {
        $status.Text = 'Testing the key...'
        $form.UseWaitCursor = $true
        $form.Refresh()
        try { $problem = Test-Key $s.Name $value } finally { $form.UseWaitCursor = $false }
        if ($problem) {
            $a = Show-Message "The key did not work.`n`n$problem`n`nSave it anyway?" 'Warning' 'YesNo' 'Button2'
            if ($a -ne 'Yes') { $status.Text = ''; return }
        }
    }

    Save-Setting $s.Name $value
    $list.Items[$i] = Get-Row $s
    $list.SelectedIndex = $i
    $status.Text = 'Saved'
}

if (-not (Test-Path $ConfigPath)) {
    [void](Show-Message 'No saved settings were found. Run Install.cmd first.' 'Warning')
    exit 1
}

# The shortcut starts this in a console window, which has nothing to show.
try {
    Add-Type -Namespace LLMAutocorrect -Name Console -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
'@
    [void][LLMAutocorrect.Console]::ShowWindow([LLMAutocorrect.Console]::GetConsoleWindow(), 0)
} catch { }

try {
    $form = New-Window $title 480 230
    $form.StartPosition = 'CenterScreen'

    $list = Add-Control $form 'ListBox' '' 12 12 456 170
    $list.IntegralHeight = $false
    $list.AccessibleName = 'Settings'
    foreach ($s in $settings) { [void]$list.Items.Add((Get-Row $s)) }
    $list.SelectedIndex = 0

    $status = Add-Control $form 'Label' '' 12 197 280 20
    $edit = Add-Control $form 'Button' '&Edit' 306 192 78 26
    $close = Add-Control $form 'Button' 'Close' 390 192 78 26
    $form.AcceptButton = $edit
    $form.CancelButton = $close

    $onEdit = {
        try { Edit-Selected }
        catch { [void](Show-Message "The setting could not be saved: $($_.Exception.Message)" 'Error') }
        [void]$list.Focus()
    }
    $edit.Add_Click($onEdit)
    $list.Add_DoubleClick($onEdit)
    $close.Add_Click({ $form.Close() })
    $form.ActiveControl = $list
    $form.Add_Shown({ $form.Activate() })

    [void]$form.ShowDialog()
} catch {
    [void](Show-Message "The settings page could not be opened: $($_.Exception.Message)" 'Error')
    exit 1
}
exit 0
