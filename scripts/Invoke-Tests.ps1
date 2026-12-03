$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$word = $null
$doc = $null
$project = $null
$exitCode = 0

function Import-Module-Source($vbProject, $path, $scratch) {
    $text = [IO.File]::ReadAllText($path) -replace "`r?`n", "`r`n"
    $tmp = Join-Path $scratch ([IO.Path]::GetFileName($path))
    [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::GetEncoding(1252))
    [void]$vbProject.VBComponents.Import($tmp)
}

function Release-ComObject($value) {
    if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value)
    }
}

$scratch = Join-Path ([IO.Path]::GetTempPath()) ('llmac-tests-' + [guid]::NewGuid().ToString('N'))

try {
    New-Item -ItemType Directory -Path $scratch | Out-Null
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Add()

    try { $project = $doc.VBProject } catch { $project = $null }
    if (-not $project) {
        throw ('Word will not allow VBA project access. Enable "Trust access to the VBA project object model" ' +
               'under File > Options > Trust Center > Trust Center Settings > Macro Settings.')
    }

    Get-ChildItem (Join-Path $repo 'src') -File |
        Where-Object { $_.Extension -eq '.bas' } |
        Sort-Object Name |
        ForEach-Object { Import-Module-Source $project $_.FullName $scratch }

    Import-Module-Source $project (Join-Path $repo 'tests\modPureLogicTests.bas') $scratch
    $result = $word.Run('modPureLogicTests.RunPureLogicTests')
    Write-Output $result
    if ($result -isnot [string] -or -not $result.StartsWith('PASS:')) {
        $exitCode = 1
    }
}
catch {
    Write-Error $_
    $exitCode = 1
}
finally {
    if ($null -ne $doc) {
        try { $doc.Close(0) } catch { Write-Warning "Could not close the temporary test document: $($_.Exception.Message)" }
    }
    if ($null -ne $word) {
        try { $word.Quit() } catch { Write-Warning "Could not quit Word cleanly: $($_.Exception.Message)" }
    }

    foreach ($value in @($project, $doc, $word)) {
        try { Release-ComObject $value }
        catch { Write-Warning "Could not release a Word COM reference: $($_.Exception.Message)" }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    if (Test-Path $scratch) {
        Remove-Item -LiteralPath $scratch -Recurse -Force
    }
}

exit $exitCode
