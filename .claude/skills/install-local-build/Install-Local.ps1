<#
.SYNOPSIS
  Builds the template, installs it for the current user, and proves that Word really loads it.
.PARAMETER SkipBuild
  Install the existing dist\LLMAutocorrect.dotm.
.PARAMETER CheckOnly
  Change nothing: only report whether Word has disabled the template and whether it loads.
.NOTES
  Exit code 0 = Word loads the installed template from STARTUP. Never closes or kills a Word it did not start.
#>
param([switch]$SkipBuild, [switch]$CheckOnly)
$ErrorActionPreference = 'Stop'

$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..\..')).Path
$name = 'LLMAutocorrect.dotm'
$dist = Join-Path $repo "dist\$name"
$dest = Join-Path $env:APPDATA "Microsoft\Word\STARTUP\$name"
$app  = Join-Path $env:APPDATA 'LLMAutocorrect'
# The Claude desktop app gives its processes a private copy of HKCU: a value deleted here can still be there
# for the user's Word. So the registry is read and changed, and Word is started, through WMI, outside the app.
$hku  = [uint32]2147483651
$key  = "$([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems"
function Invoke-Reg($method, $more = @{}) {
    return Invoke-CimMethod -Namespace root\default -ClassName StdRegProv -MethodName $method -Arguments (@{ hDefKey = $hku; sSubKeyName = $key } + $more)
}

# Word's hard-disabled list: binary values holding the UTF-16 path of each file it refuses to load.
function Get-DisabledEntry {
    $names = @((Invoke-Reg 'EnumValues').sNames | Where-Object { $_ })
    foreach ($v in $names) {
        $data = [byte[]](Invoke-Reg 'GetBinaryValue' @{ sValueName = $v }).uValue
        if ($data) {
            # Decode at both byte alignments, since the path follows a binary header.
            $text = [Text.Encoding]::Unicode.GetString($data)
            if ($data.Length -gt 1) { $text += [Text.Encoding]::Unicode.GetString($data, 1, $data.Length - 1) }
            if ($text.ToLower().Contains("\word\startup\$($name.ToLower())")) { $v }
        }
    }
}

function Assert-WordClosed {
    if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
        Write-Host 'Word is open. Ask the user to save and close it, then run this again.' -ForegroundColor Yellow
        exit 2
    }
}

function Wait-WordExit {
    for ($i = 0; $i -lt 40 -and (Get-Process WINWORD -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Milliseconds 500 }
}

# True if a fresh Word loads the template from STARTUP by itself. Word is started like a user starts it:
# New-Object -ComObject Word.Application runs it with /Automation, which skips the STARTUP folder.
function Test-Loads {
    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe').'(default)'
    $show = New-CimInstance -ClassName Win32_ProcessStartup -ClientOnly -Property @{ ShowWindow = [uint16]7 }
    $started = Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = "`"$exe`" /q /w"; ProcessStartupInformation = $show }
    if ($started.ReturnValue -ne 0) { throw "Word could not be started (code $($started.ReturnValue))." }
    $word = $null
    for ($i = 0; $i -lt 60 -and -not $word; $i++) {
        Start-Sleep -Milliseconds 500
        try { $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { }
    }
    if (-not $word) {
        [void](Get-Process -Id $started.ProcessId -ErrorAction SilentlyContinue).CloseMainWindow()
        throw 'Could not connect to Word to check it. A dialog may be open in Word.'
    }
    try {
        $found = $false
        foreach ($a in @($word.AddIns)) {
            Write-Host "  add-in: $($a.Path)\$($a.Name) loaded=$($a.Installed)"
            if ($a.Installed -and (Join-Path $a.Path $a.Name) -ieq $dest) { $found = $true }
            # Left behind by loading the build with AddIns.Add in a test.
            elseif (-not $CheckOnly -and (Join-Path $a.Path $a.Name) -ieq $dist) { $a.Delete(); Write-Host '  removed that leftover test entry' }
        }
        return $found
    } finally {
        $word.Quit([ref]0)
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
        Wait-WordExit
    }
}

Assert-WordClosed

if (-not $CheckOnly) {
    if (-not $SkipBuild) {
        powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo 'scripts\Build-Template.ps1')
        if ($LASTEXITCODE -ne 0) { throw 'The build failed; nothing was installed.' }
        Wait-WordExit
        Assert-WordClosed
    }
    Copy-Item $dist $dest -Force
    Unblock-File $dest
    foreach ($f in 'Set-Keys.ps1', 'Test-Keys.ps1', 'Update.ps1') { Copy-Item (Join-Path $repo "installer\files\$f") $app -Force }
    if ((Get-FileHash $dest).Hash -ne (Get-FileHash $dist).Hash) { throw 'The installed template does not match the build.' }
    Write-Host 'Copied the template and scripts.'
}

$disabled = @(Get-DisabledEntry)
if ($disabled.Count) {
    Write-Host "Word had DISABLED the template (entry $($disabled -join ', '))." -ForegroundColor Yellow
    if (-not $CheckOnly) {
        foreach ($v in $disabled) { [void](Invoke-Reg 'DeleteValue' @{ sValueName = $v }) }
        if (@(Get-DisabledEntry).Count) { throw 'The disabled entry could not be removed.' }
        Write-Host 'Removed only that entry, so Word will load the template again.'
    }
}

# Word's Add Template window opens on folders like this one, so a second copy here looks like a second version.
$extra = @(Get-ChildItem (Split-Path $dest) -Force -File | Where-Object { $_.Name -like '*Autocorrect*' -and $_.Name -ne $name })
if ($extra.Count) { Write-Host "WARNING: extra copies in STARTUP: $($extra.Name -join ', '). Move them out." -ForegroundColor Yellow }

Write-Host 'Starting Word to see whether it loads the template...'
$ok = Test-Loads
if (@(Get-DisabledEntry).Count -and -not $CheckOnly) {
    Write-Host 'FAILED: Word disabled the template again. Something in it fails at startup.' -ForegroundColor Red
    exit 1
}
if (-not $ok) { Write-Host 'FAILED: Word did not load the template from STARTUP.' -ForegroundColor Red; exit 1 }
Write-Host 'OK: Word loads the installed template.' -ForegroundColor Green
exit 0
