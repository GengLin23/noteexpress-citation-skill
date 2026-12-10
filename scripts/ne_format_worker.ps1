# Invoked on a disposable copy by format_ne_docx.py.
[CmdletBinding()]
param([Parameter(Mandatory)][string]$DocumentPath,
      [Parameter(Mandatory)][ValidateSet('word','wps')][string]$Engine,
      [Parameter(Mandatory)][string]$Receipt, [string]$StyleName)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class CitationHostWindow {
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
}
'@

function Get-CitationSnapshot($Document) {
    $refs = 0
    $bib = 0
    $pending = 0
    $text = [Text.StringBuilder]::new()
    foreach ($f in $Document.Fields) {
        $code = ([string]$f.Code.Text).TrimStart()
        if ($code -match '^ADDIN NE\.Ref\.') {
            $refs++
            $value = ([string]$f.Result.Text).Trim()
            if (-not $value -or $value.Contains('[?]')) { $pending++ }
            [void]$text.AppendLine($value)
        } elseif ($code -match '^ADDIN NE\.Bib(?:\s|$)') {
            $value = ([string]$f.Result.Text).Trim()
            if ($value) { $bib++ }
            [void]$text.AppendLine($value)
        }
    }
    return [pscustomobject]@{Refs=$refs; Bib=$bib; Pending=$pending; Text=$text.ToString()}
}

$existing = @(Get-Process -Name WINWORD,wps -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$hosts = @($Engine)
$app = $doc = $addin = $null
$own = $false
try {
    foreach ($kind in $hosts) {
        $prog = if ($kind -eq 'wps') { 'KWPS.Application' } else { 'Word.Application' }
        try { $app = New-Object -ComObject $prog } catch { continue }
        [uint32]$appPid = 0
        try { [void][CitationHostWindow]::GetWindowThreadProcessId([IntPtr]$app.Hwnd,[ref]$appPid) } catch {}
        $own = $appPid -ne 0 -and $existing -notcontains [int]$appPid
        if ($app.Documents.Count -gt 0 -or ($appPid -ne 0 -and !$own)) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
            $app=$null
            continue
        }
        if (!$appPid) {
            # WPS and Word can expose an invisible automation object with no
            # window handle until a document is opened. Only use an empty host.
            if ($app.Windows.Count -gt 0 -or $app.Visible) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
                $app=$null
                continue
            }
        }
        break
    }
    if (!$app) { throw 'No independent Word/WPS automation instance available.' }
    if ($own) { $app.Visible=$false; $app.DisplayAlerts=0 }
    Write-Output "Opening scratch document in $kind"
    $doc=$app.Documents.Open($DocumentPath,$false,$false)
    if ($doc.ReadOnly) { throw 'The scratch document opened read-only.' }
    if (!$own) {
        try {
            [uint32]$windowPid=0
            [void][CitationHostWindow]::GetWindowThreadProcessId([IntPtr]$doc.ActiveWindow.Hwnd,[ref]$windowPid)
            $own=$windowPid -ne 0 -and $existing -notcontains [int]$windowPid
        } catch {}
    }
    if ($own) {
        $app.DisplayAlerts=0
        if (!$appPid) { $appPid=$windowPid }
        Write-Output "Private Office PID=$appPid Office version=$($app.Version)"
    }
    $before=Get-CitationSnapshot $doc
    Write-Output "Opened: refs=$($before.Refs) bibliography=$($before.Bib)"
    if ($StyleName) {
        $styleDir=Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'NoteExpress/Styles'
        if ([IO.Path]::GetFileName($StyleName) -ne $StyleName -or !(Test-Path -LiteralPath (Join-Path $styleDir ($StyleName+'.nes')) -PathType Leaf)) {
            throw "Requested NoteExpress style file not found: $StyleName"
        }
        try { $doc.Variables.Item('ne_stylename').Value=$StyleName }
        catch { [void]$doc.Variables.Add('ne_stylename',$StyleName) }
    }
    $addin=New-Object -ComObject NEWeb.WordAddinHost
    [void]$addin.OnLoaded()
    [void]$addin.AttachApp($app)
    if ($app.Documents.Count -ne 1 -or $app.ActiveDocument.FullName -ne $doc.FullName) { throw 'Active document changed; aborting.' }
    [void]$addin.OnDocumentChanged()
    # An already formatted copy can contain a complete but stale bibliography.
    # A disposable result marker must be replaced by this actual refresh.
    if ($before.Refs -gt 0 -and !$before.Pending) {
        foreach ($field in $doc.Fields) {
            if (([string]$field.Code.Text).TrimStart() -match '^ADDIN NE\.Ref\.') {
                $field.Result.Text='[?]'
                break
            }
        }
        if (!(Get-CitationSnapshot $doc).Pending) { throw 'Could not mark the scratch field for refresh.' }
    }
    Write-Output 'Dispatching Quick Format'
    [void]$addin.OnButtonClicked('NEW.QuickFormat')
    Write-Output 'Quick Format returned'
    $stable=0
    $last=$null
    while ($stable -lt 3) {
        Start-Sleep -Milliseconds 450
        $state=Get-CitationSnapshot $doc
        $ready=($state.Pending -eq 0 -and (($before.Refs -gt 0 -and $state.Refs -gt 0 -and $state.Bib -gt 0) -or ($before.Refs -eq 0 -and $state.Refs -eq 0 -and $state.Bib -eq 0)))
        if ($ready -and $null -ne $last -and $state.Text -ceq $last.Text -and $state.Refs -eq $last.Refs) { $stable++ } else { $stable=0 }
        $last=$state
    }
    Write-Output 'Saving refreshed copy'
    $doc.Save()
    $doc.Close(0)
    $doc=$null
    $doc=$app.Documents.Open($DocumentPath,$false,$true)
    $saved=Get-CitationSnapshot $doc
    if ($saved.Refs -ne $state.Refs -or $saved.Bib -ne $state.Bib -or $saved.Text -cne $state.Text) { throw 'Citation results changed after reopening the saved document.' }
    $actualStyle=try { [string]$doc.Variables.Item('ne_stylename').Value } catch { '' }
    if ($StyleName -and $actualStyle -ne $StyleName) { throw 'The requested style did not persist.' }
    $doc.Close(0)
    $doc=$null
    $summary=@{engine=$kind;refs=$saved.Refs;bibliographies=$saved.Bib;style=$actualStyle;reopened=$true}
    [IO.File]::WriteAllText(($Receipt+'.tmp'),($summary | ConvertTo-Json -Compress))
    [IO.File]::Move(($Receipt+'.tmp'),$Receipt)
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    [IO.File]::WriteAllText(($Receipt+'.error'),$_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $doc) { try { $doc.Close(0) } catch {} }
    if ($null -ne $app -and $own) { try { if ($app.Documents.Count -eq 0) { $app.Quit() } } catch {} }
    if ($null -ne $addin) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($addin) } catch {} }
    if ($null -ne $app) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {} }
}

