[CmdletBinding()]
param(
    [string]$Workbook,
    [string]$SourceRoot,
    [string[]]$Component,
    [switch]$Apply,
    [string]$ConfirmPlan,
    [string]$StructureManifest,
    [string]$ConfirmStructure,
    [string]$RestoreBackup,
    [switch]$KeepCurrent,
    [ValidateRange(5,3600)][int]$TimeoutSeconds = 180,
    [Parameter(DontShow)][string]$WorkerJob
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$utf8 = [Text.UTF8Encoding]::new($false, $true)
$repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
function Hash([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }
function TextHash([string]$Value) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { [BitConverter]::ToString($sha.ComputeHash($utf8.GetBytes($Value))).Replace('-', '') }
    finally { $sha.Dispose() }
}
function Write-Json($Path, $Value) {
    $tempPath = "$Path.$([guid]::NewGuid()).tmp"
    $bytes = $utf8.GetBytes((ConvertTo-Json -InputObject $Value -Depth 40))
    $stream = [IO.File]::Open($tempPath,'CreateNew','Write','None')
    try { $stream.Write($bytes,0,$bytes.Length); $stream.Flush($true) } finally { $stream.Dispose() }
    if ([IO.File]::Exists($Path)) { [IO.File]::Replace($tempPath,$Path,"$tempPath.previous"); [IO.File]::Delete("$tempPath.previous") }
    else { [IO.File]::Move($tempPath,$Path) }
}
function Read-Json($Path) { ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($Path, $utf8)) }
function Normalize-Code([string]$Value) { ($Value -replace '\r\n?|\n', "`r`n") -replace '(?:\r\n)+\z', '' }
function Release($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object)
    }
}
function Set-Stage([string]$Stage) {
    [IO.File]::WriteAllText((Join-Path $job.Directory 'stage.txt'), $Stage, $utf8)
}
function Read-Code($Module) {
    if ($Module.CountOfLines) { Normalize-Code ($Module.Lines(1, $Module.CountOfLines)) }
    else { '' }
}
function Set-Code($Module, [string]$Wanted) {
    $old = Read-Code $Module
    if ([string]::Equals($old,$Wanted,[StringComparison]::Ordinal)) { return }
    $before = @()
    $after = @()
    if ($Module.CountOfLines) { $before = @($Module.Lines(1, $Module.CountOfLines) -split '\r\n') }
    if ($Wanted.Length) { $after = @($Wanted -split '\r\n') }
    $left = Join-Path $job.Directory 'before.txt'
    $right = Join-Path $job.Directory 'after.txt'
    [IO.File]::WriteAllText($left,($before -join [char]10),$utf8)
    [IO.File]::WriteAllText($right,($after -join [char]10),$utf8)
    $diff = @(& $job.Git -c core.autocrlf=false diff --no-index --no-ext-diff --no-textconv --text --no-color --unified=0 -- $left $right)
    if ($LASTEXITCODE -ne 1) { throw 'Cannot compute line ranges' }
    $ranges = @($diff | Where-Object { $_ -match '^@@ ' })
    [array]::Reverse($ranges)
    foreach ($range in $ranges) {
        if ($range -notmatch '^@@ -(\d+)(?:,(\d+))? \+(\d+)(?:,(\d+))? @@') { throw 'Invalid diff range' }
        $first = [int]$Matches[1]
        $remove = if ($Matches.ContainsKey(2)) { [int]$Matches[2] } else { 1 }
        $start = [int]$Matches[3]-1
        $insert = if ($Matches.ContainsKey(4)) { [int]$Matches[4] } else { 1 }
        if (-not $remove) { $first++ }
        if ($remove -eq 1 -and $insert -eq 1) { $Module.ReplaceLine($first,$after[$start]) }
        else {
            if ($remove) { $Module.DeleteLines($first,$remove) }
            if ($insert) { $Module.InsertLines($first,($after[$start..($start+$insert-1)] -join [Environment]::NewLine)) }
        }
    }
    if (-not [string]::Equals((Read-Code $Module),$Wanted,[StringComparison]::Ordinal)) { throw 'CodeModule write/read mismatch' }
}
function Read-Design($Object, [bool]$IsForm) {
    $values = [ordered]@{ Type = [Microsoft.VisualBasic.Information]::TypeName($Object) }
    $names = @('Name','Caption','Left','Top','Width','Height','Visible','Enabled','TabIndex','TabStop',
        'BackColor','ForeColor','BorderStyle','SpecialEffect','ControlSource','RowSource','ColumnCount',
        'ColumnWidths','MultiSelect','Style','Tag','Locked','TextAlign','Default','Cancel','WordWrap',
        'FontName','FontSize','FontBold','FontItalic','PicturePosition','PictureSizeMode')
    foreach ($name in $names) {
        $property = $Object.PSObject.Properties[$name]
        if ($null -eq $property) { $values[$name] = '<not exposed>'; continue }
        $value = $null
        try {
            $value = $property.Value
            if ($null -eq $value -or $value -is [ValueType] -or $value -is [string]) { $values[$name] = $value }
            else { $values[$name] = '<object unavailable>' }
        } catch { $values[$name] = '<getter unavailable>' }
        finally { Release $value }
    }
    foreach ($name in @('Controls','Pages','Tabs')) {
        $property = $Object.PSObject.Properties[$name]
        if ($null -eq $property) {
            if ($IsForm -and $name -eq 'Controls') { throw 'Form Controls collection unavailable' }
            continue
        }
        $items = $property.Value
        try {
            $children = @()
            for ($i=0; $i -lt $items.Count; $i++) {
                $item = $items.Item($i)
                try { $children += Read-Design $item $false } finally { Release $item }
            }
            $values[$name] = $children
        } finally { Release $items }
    }
    return $values
}
function Read-Attributes($Component) {
    $extension = switch ([int]$Component.Type) { 1 { 'bas' } 3 { 'frm' } default { 'cls' } }
    $file = Join-Path $job.Directory ($Component.Name + '.' + $extension)
    $Component.Export($file)
    # Latin-1 maps every exported byte to one character without lossy decoding.
    $raw = [Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes($file))
    $attrs = @([regex]::Matches($raw,'(?im)^Attribute [^\r\n]+') | ForEach-Object { $_.Value })
    if (-not ($attrs -match '^Attribute VB_Name = ')) { throw "Missing export attributes: $($Component.Name)" }
    return (($attrs | Where-Object { $_ -notmatch '^Attribute VB_Name = ' }) -join [char]10)
}
function Read-Project($Collection) {
    for ($i=1; $i -le $Collection.Count; $i++) {
        $item = $Collection.Item($i)
        $module = $designer = $null
        try {
            $module = $item.CodeModule
            $design = $null
            if ([int]$item.Type -eq 3) {
                $designer = $item.Designer
                $layout = Read-Design $designer $true
                $properties = $item.Properties
                try {
                    foreach ($name in 'Caption','Width','Height','StartUpPosition') {
                        $property = $null
                        try {
                            $property = $properties.Item($name)
                            $layout["Form.$name"] = $property.Value
                        } catch { $layout["Form.$name"] = '<getter unavailable>' }
                        finally { Release $property }
                    }
                } finally { Release $properties }
                $design = ConvertTo-Json -InputObject $layout -Depth 30 -Compress
            }
            [pscustomobject]@{ Name=[string]$item.Name; Type=[int]$item.Type; Code=(Read-Code $module); Attributes=(Read-Attributes $item); Design=$design }
        } finally { Release $designer; Release $module; Release $item }
    }
}
function Compile-Project($Excel, $Project) {
    $vbe = $active = $bars = $command = $null
    try {
        $vbe = $Excel.VBE
        $vbe.ActiveVBProject = $Project
        $active = $vbe.ActiveVBProject
        if (-not [object]::ReferenceEquals($active,$Project)) { throw 'Unexpected active VBE project' }
        $bars = $vbe.CommandBars
        $command = $bars.FindControl([Type]::Missing,578)
        if ($null -eq $command -or $command.Id -ne 578 -or -not $command.Enabled) {
            throw 'VBE compile command 578 unavailable before Execute'
        }
        Set-Stage 'Compile: command 578 enabled; calling Execute'
        try { $command.Execute() } catch { throw "Compile command error: $_" }
        for ($sample=0; $sample -lt 3; $sample++) {
            Start-Sleep -Milliseconds 150
            $observed = $vbe.ActiveVBProject
            try {
                if (-not [VbaSyncWindow]::IsWindowEnabled([IntPtr]$Excel.Hwnd) -or
                    -not [object]::ReferenceEquals($observed,$Project) -or [int]$active.Mode -ne 2 -or
                    $command.Enabled) { throw 'Compile result indeterminate: project, mode or command state' }
            } finally { Release $observed }
        }
        'Compilation: ID 578 Enabled=True -> False; Mode=2'
    } finally { Release $command; Release $bars; Release $active; Release $vbe }
}
function Invoke-Worker {
    Add-Type -AssemblyName Microsoft.VisualBasic
    $app = $books = $book = $project = $items = $null
    $owned = $false
    try {
        Set-Stage 'Creating isolated Excel instance'
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class VbaSyncWindow {
    [DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr hwnd);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
}
'@
        $existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $app = New-Object -ComObject Excel.Application
        [uint32]$excelId = 0
        [void][VbaSyncWindow]::GetWindowThreadProcessId([IntPtr]$app.Hwnd,[ref]$excelId)
        $identified = @(Get-Process -Id $excelId -ErrorAction Stop)
        if ($excelId -in $existing -or $identified[0].ProcessName -ine 'EXCEL') { throw 'Excel window does not belong to the dedicated process' }
        $owned = $true
        Write-Json (Join-Path $job.Directory 'owner.json') @{
            Id=$excelId; Started=$identified[0].StartTime.ToUniversalTime().Ticks.ToString()
        }
        $app.EnableEvents = $false
        $app.AutomationSecurity = 3
        $app.DisplayAlerts = $false
        $books = $app.Workbooks
        if ($books.Count -ne 0) { throw 'Unexpected workbooks in the dedicated instance' }
        Set-Stage 'Opening workbook'
        $readOnly = $job.Mode -ne 'Edit'
        $book = $books.Open($job.Book,0,$readOnly)
        if ([bool]$book.ReadOnly -ne $readOnly -or $app.EnableEvents -or [int]$app.AutomationSecurity -ne 3) {
            throw 'Workbook open flags or macro suppression could not be verified'
        }
        Set-Stage 'Reading VBProject'
        $project = $book.VBProject
        if ($null -eq $project -or $project.Protection -ne 0) { throw 'VBProject unavailable or locked' }
        $items = $project.VBComponents
        if ($job.Mode -eq 'Edit') {
            Set-Stage 'Applying approved component operations'
            foreach ($action in $job.Actions) {
                $item = $module = $null
                try {
                    if ($action.Kind -in @('Remove','Rename','Replace')) {
                        $item = $items.Item($action.Name)
                        if ($action.Kind -eq 'Rename') { $item.Name = $action.NewName; continue }
                        $items.Remove($item)
                        Release $item
                        $item = $null
                        if ($action.Kind -eq 'Remove') { continue }
                    }
                    if ($action.Kind -in @('Add','Replace')) {
                        $item = $items.Add(1)
                        $item.Name = $action.Name
                    } else { $item = $items.Item($action.Name) }
                    $module = $item.CodeModule
                    Set-Code $module ([string]$action.Code)
                } finally { Release $module; Release $item }
            }
            $compilation = Compile-Project $app $project
            Set-Stage 'Saving working copy'
            $book.Save()
        } else { $compilation = $null }
        Set-Stage 'Reading component code and form design'
        Write-Json (Join-Path $job.Directory 'result.json') @{
            Components=@(Read-Project $items); Compilation=$compilation
        }
    } finally {
        try {
            Release $items; Release $project
            if ($null -ne $book) { $book.Close($false) }
        } finally {
            try { if ($owned) { $app.Quit() } }
            finally { Release $book; Release $books; Release $app }
        }
        if ($owned -and -not $identified[0].WaitForExit(6000)) { throw 'Dedicated Excel process did not exit' }
    }
}
if ($WorkerJob) {
    try {
        $job = Read-Json $WorkerJob
        if ($job.Mode -cnotin @('Read','Edit') -or
            ($job.Mode -eq 'Edit' -and ($job.Book -ine (Join-Path (Split-Path -Parent $job.Directory) 'candidate.xlsm') -or
                $job.Book -notlike (Join-Path $repo '.vba-sync-private\*\candidate.xlsm')))) {
            throw 'Worker may edit only its private working copy'
        }
        Invoke-Worker
        [IO.File]::WriteAllText((Join-Path $job.Directory 'complete.txt'),'OK',$utf8)
        exit 0
    }
    catch {
        $message = $_.Exception
        while ($null -ne $message) {
            [Console]::Error.WriteLine(('{0:X8} {1}' -f $message.HResult,$message.Message))
            $message = $message.InnerException
        }
        exit 1
    }
}

function Initialize-DialogReader {
    if ('VbaSyncDialog' -as [type]) { return }
    Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class VbaSyncDialog {
    delegate bool Visitor(IntPtr w, IntPtr data);
    [DllImport("user32")] static extern bool EnumWindows(Visitor f, IntPtr data);
    [DllImport("user32")] static extern bool EnumChildWindows(IntPtr w, Visitor f, IntPtr data);
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr w, out uint pid);
    [DllImport("user32")] static extern bool IsWindowVisible(IntPtr w);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr w,StringBuilder text,int count);
    [DllImport("user32",CharSet=CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr w,uint msg,UIntPtr size,StringBuilder text,uint flags,uint timeout,out UIntPtr result);
    static string Read(IntPtr w) {
        var text=new StringBuilder(512); UIntPtr result;
        SendMessageTimeout(w,13,(UIntPtr)512,text,2,50,out result);
        return text.ToString();
    }
    public static string Find(uint pid) {
        var lines=new List<string>();
        EnumWindows(delegate(IntPtr w,IntPtr ignored) {
            uint id; GetWindowThreadProcessId(w,out id);
            if(id!=pid || !IsWindowVisible(w)) return true;
            var cls=new StringBuilder(64); GetClassName(w,cls,64);
            if(cls.ToString()!="#32770") return true;
            lines.Add(Read(w));
            EnumChildWindows(w,delegate(IntPtr child,IntPtr arg) {
                if(lines.Count>=16) return false;
                lines.Add(Read(child)); return true;
            },IntPtr.Zero);
            return false;
        },IntPtr.Zero);
        return String.Join(" ",lines).Trim();
    }
}
"@
}
function Invoke-Excel([string]$Mode, [string]$Book, $Actions=@()) {
    $directory = (New-Item -ItemType Directory -Path (Join-Path $run ([guid]::NewGuid()))).FullName
    $jobFile = Join-Path $directory 'job.json'
    Write-Json $jobFile @{ Directory=$directory; Mode=$Mode; Book=$Book; Git=$git; Actions=@($Actions) }
    $shell = (Get-Process -Id $PID).Path
    $args = @('-NoProfile','-NonInteractive','-File',('"{0}"' -f $PSCommandPath),
        '-WorkerJob',('"{0}"' -f $jobFile))
    $stdout = Join-Path $directory 'stdout.txt'
    $stderr = Join-Path $directory 'stderr.txt'
    $worker = Start-Process -FilePath $shell -ArgumentList $args -WindowStyle Hidden -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr
    $null = $worker.Handle
    $stageFile = Join-Path $directory 'stage.txt'
    try {
        Initialize-DialogReader
        $timer = [Diagnostics.Stopwatch]::StartNew()
        while (-not $worker.WaitForExit(300)) {
            $stage = try { [IO.File]::ReadAllText($stageFile) } catch { 'worker startup or phase transition' }
            $dialog = ''
            $ownerFile = Join-Path $directory 'owner.json'
            if ([IO.File]::Exists($ownerFile)) {
                $identity = Read-Json $ownerFile
                $dialog = [VbaSyncDialog]::Find([uint32]$identity.Id)
                if ($stage -like 'Compile:*' -and $dialog -match '(?i)compile error|\u043e\u0448\u0438\u0431\u043a\u0430 \u043a\u043e\u043c\u043f\u0438\u043b\u044f\u0446\u0438\u0438') {
                    throw "Compiler error reported by VBE: $dialog"
                }
            }
            if ($timer.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
                throw "Excel/COM timeout. Result indeterminate. Stage: $stage. Dialog: $dialog"
            }
        }
        if (-not (Test-Path -LiteralPath (Join-Path $directory 'complete.txt')) -or
            ($null -ne $worker.ExitCode -and $worker.ExitCode -ne 0)) {
            throw ("Excel worker failed (exit $($worker.ExitCode)): " + [IO.File]::ReadAllText($stderr))
        }
        Read-Json (Join-Path $directory 'result.json')
    } finally {
        if (-not $worker.HasExited) { $worker.Kill(); [void]$worker.WaitForExit(5000) }
        $ownerPath = Join-Path $directory 'owner.json'
        if (Test-Path -LiteralPath $ownerPath) {
            $owner = Read-Json $ownerPath
            $excel = Get-Process -Id $owner.Id -ErrorAction SilentlyContinue
            if ($null -ne $excel -and $excel.ProcessName -ieq 'EXCEL' -and
                $excel.StartTime.ToUniversalTime().Ticks.ToString() -ceq $owner.Started) {
                $excel.Kill()
                if (-not $excel.WaitForExit(5000)) { throw 'Could not confirm Excel process exit' }
            }
        }
    }
}

function Read-Sources {
    $seen = @{}
    $types = @{ Modules=@('Module',1); Forms=@('Form',3); Sheets=@('Document',100) }
    foreach ($folder in @('Modules','Forms','Sheets')) {
        foreach ($file in @(Get-ChildItem -LiteralPath (Join-Path $SourceRoot $folder) -File -Filter '*.txt' | Sort-Object Name)) {
            if ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Source is a reparse point: $($file.FullName)" }
            $bytes = [IO.File]::ReadAllBytes($file.FullName)
            $raw = $utf8.GetString($bytes)
            $raw = $raw.TrimStart([char]0xFEFF)
            $lines = $raw -split '\r\n|\r|\n'
            if ($lines.Length -lt 3 -or $lines[0] -cne ('='*78) -or $lines[2] -cne ('='*78) -or
                $lines[1] -cnotmatch '^COMPONENT: (\S+)   TYPE: (Module|Form|Document)$') { throw "Invalid source header: $($file.FullName)" }
            $name = $Matches[1]
            if (-not [string]::Equals($name,$file.BaseName,[StringComparison]::Ordinal) -or $Matches[2] -cne $types[$folder][0] -or
                $name -notmatch '^\p{L}[\p{L}\p{Nd}_]{0,30}$' -or $seen.ContainsKey($name)) {
                throw "Invalid or duplicate source name/type: $($file.FullName)"
            }
            $seen[$name] = $true
            $body = Normalize-Code (($lines | Select-Object -Skip 3) -join "`r`n")
            if ($body -match '(?im)^\s*Attribute\s+' -or $body.Contains([char]0)) { throw "Unsupported attribute or NUL: $($file.FullName)" }
            [pscustomobject]@{ Name=$name; Type=[int]$types[$folder][1]; Code=$body;
                Digest=(TextHash ($utf8.GetString($bytes))) }
        }
    }
}
function Show-Diff([string]$Before,[string]$After) {
    $a = @($Before -split '\r\n')
    $b = @($After -split '\r\n')
    $start = 0
    while ($start -lt [Math]::Min($a.Count,$b.Count) -and [string]::Equals($a[$start],$b[$start],[StringComparison]::Ordinal)) { $start++ }
    $tail = 0
    while ($tail -lt ([Math]::Min($a.Count,$b.Count)-$start) -and
           [string]::Equals($a[$a.Count-1-$tail],$b[$b.Count-1-$tail],[StringComparison]::Ordinal)) { $tail++ }
    $output = @("@@ $($start+1) @@")
    for ($i=$start; $i -lt $a.Count-$tail; $i++) { $output += '- ' + $a[$i] }
    for ($i=$start; $i -lt $b.Count-$tail; $i++) { $output += '+ ' + $b[$i] }
    $output
}

function Read-Structure {
    if (-not $StructureManifest) { return }
    $operations = Read-Json $StructureManifest
    if (-not @($operations).Count) { throw 'Empty structure manifest' }
    foreach ($operation in $operations) {
        foreach ($field in 'Kind','Name','Reason','Dependencies','Impact','RelatedChanges','Recovery') {
            $property = $operation.PSObject.Properties[$field]
            if ($null -eq $property -or $property.Value -isnot [string] -or
                [string]::IsNullOrWhiteSpace($property.Value)) { throw "Structure manifest requires $field" }
        }
        if ($operation.Kind -cnotin @('Remove','Rename','Replace')) { throw 'Unknown structural operation' }
        if ($operation.Kind -eq 'Rename' -and ($null -eq $operation.PSObject.Properties['NewName'] -or
            $operation.NewName -notmatch '^\p{L}[\p{L}\p{Nd}_]{0,30}$')) { throw 'Invalid rename destination' }
        $operation
    }
}
function Index-Components($Items) {
    $index = @{}
    foreach ($item in $Items) {
        if ($index.ContainsKey($item.Name)) { throw "Duplicate component: $($item.Name)" }
        $index[$item.Name] = $item
    }
    return $index
}
function Compare-Project($Expected, $Actual) {
    if ($Expected.Count -ne $Actual.Count) { throw 'Component count changed unexpectedly' }
    foreach ($name in $Expected.Keys) {
        if (-not $Actual.ContainsKey($name)) { throw "Missing component: $name" }
        if ($null -ne $Expected[$name].Attributes -and -not [string]::Equals($Expected[$name].Attributes,$Actual[$name].Attributes,[StringComparison]::Ordinal)) {
            throw "Hidden attribute mismatch: $name"
        }
        if ( -not [string]::Equals($Expected[$name].Name,$Actual[$name].Name,[StringComparison]::Ordinal) -or
            $Expected[$name].Type -ne $Actual[$name].Type -or -not [string]::Equals($Expected[$name].Code,$Actual[$name].Code,[StringComparison]::Ordinal) -or
            -not [string]::Equals($Expected[$name].Design,$Actual[$name].Design,[StringComparison]::Ordinal)) {
            throw "Component code, identity or checked form structure differs: $name"
        }
    }
}
function Package-Signatures([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $parts = @{}
        foreach ($entry in $zip.Entries) {
            if ($parts.ContainsKey($entry.FullName)) { throw "Duplicate ZIP entry: $($entry.FullName)" }
            $stream = $entry.Open()
            try {
                if ($entry.FullName -match '^(xl/(workbook|styles|worksheets/sheet[0-9]+)|docProps/core)\.xml$') {
                    $xml = [xml]::new()
                    $xml.XmlResolver = $null
                    $xml.Load($stream)
                    $parts[$entry.FullName] = $xml
                } elseif ($entry.FullName -ceq 'xl/vbaProject.bin') {
                    $parts[$entry.FullName] = 'VBA verified separately'
                } else {
                    $sha = [Security.Cryptography.SHA256]::Create()
                    try { $parts[$entry.FullName] = [Convert]::ToBase64String($sha.ComputeHash($stream)) }
                    finally { $sha.Dispose() }
                }
            } finally { $stream.Dispose() }
        }
        $styles = $parts['xl/styles.xml']
        $formats = $styles.SelectSingleNode("/*/*[local-name()='cellXfs']")
        $definitions = @($formats.ChildNodes | ForEach-Object { $_.OuterXml })
        foreach ($name in @($parts.Keys | Where-Object { $_ -match '^xl/worksheets/sheet[0-9]+\.xml$' })) {
            $xml = $parts[$name]
            foreach ($node in $xml.SelectNodes("//*[local-name()='c' or local-name()='row' or local-name()='col']")) {
                $attribute = if ($node.LocalName -eq 'col') { 'style' } else { 's' }
                $value = $node.GetAttribute($attribute)
                $index = if ($value) { [int]$value } else { continue }
                $node.SetAttribute($attribute,(TextHash $definitions[$index]))
            }
            $merges = $xml.SelectSingleNode("/*/*[local-name()='mergeCells']")
            if ($null -ne $merges) {
                $sorted = @($merges.ChildNodes | Sort-Object -Property { $_.GetAttribute('ref') })
                foreach ($node in $sorted) { [void]$merges.AppendChild($node) }
            }
            $parts[$name] = TextHash $xml.OuterXml
        }
        foreach ($format in @($formats.ChildNodes | Sort-Object OuterXml -CaseSensitive)) { [void]$formats.AppendChild($format) }
        $parts['xl/styles.xml'] = TextHash $styles.OuterXml
        $xml = $parts['xl/workbook.xml']
        foreach ($node in $xml.SelectNodes("//*[local-name()='absPath' or local-name()='revisionPtr' or local-name()='workbookView']")) {
            foreach ($attr in @('url','documentId','windowHeight','windowWidth','xWindow','yWindow')) { $node.RemoveAttribute($attr) }
        }
        $parts['xl/workbook.xml'] = TextHash $xml.OuterXml
        $xml = $parts['docProps/core.xml']
        foreach ($node in $xml.SelectNodes("/*/*[local-name()='modified' or local-name()='lastModifiedBy']")) { [void]$node.ParentNode.RemoveChild($node) }
        $parts['docProps/core.xml'] = TextHash $xml.OuterXml
        return $parts
    } finally { $zip.Dispose() }
}
function Assert-Package($Original, $Candidate) {
    $before = Package-Signatures $Original
    $after = Package-Signatures $Candidate
    $differences = @(($before.Keys + $after.Keys | Sort-Object -Unique) | Where-Object {
        -not $before.ContainsKey($_) -or -not $after.ContainsKey($_) -or $before[$_] -cne $after[$_]
    })
    if ($differences.Count) { throw ('Unexpected workbook package differences: ' + ($differences -join ', ')) }
}
function Assert-Replaceable([string]$Path) {
    $probe = [IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
    $probe.Dispose()
}
function Install-Verified([string]$Candidate,[string]$ExpectedBase,[string]$ExpectedCandidate,[string]$Backup) {
    Assert-Replaceable $Workbook
    if ((Hash $Workbook) -cne $ExpectedBase -or (Hash $Candidate) -cne $ExpectedCandidate -or
        (Hash $Backup) -cne $ExpectedBase) { throw 'Book, backup or candidate changed' }
    $verified = Join-Path $run 'verified.xlsm'
    [IO.File]::Copy($Candidate,$verified,$false)
    if ((Hash $verified) -cne $ExpectedCandidate) { throw 'Retained candidate hash mismatch' }
    $displaced = Join-Path $run 'displaced.xlsm'
    $journal = Join-Path $run 'transaction.json'
    $state = @{ Workbook=$Workbook; Before=$ExpectedBase; Candidate=$ExpectedCandidate; Stage='Installing' }
    Write-Json $journal $state
    try {
        # Reserve the old version without overwriting a file created by another process.
        [IO.File]::Move($Workbook,$displaced)
        if ((Hash $displaced) -cne $ExpectedBase) {
            if (-not [IO.File]::Exists($Workbook)) { [IO.File]::Copy($displaced,$Workbook,$false) }
            throw 'Target changed before installation; all versions retained'
        }
        [IO.File]::Move($Candidate,$Workbook)
        if ((Hash $Workbook) -cne $ExpectedCandidate -or (Hash $displaced) -cne $ExpectedBase) {
            throw 'Installation conflict; inspect target, displaced version and backup'
        }
        $state.Stage = 'Installed'
        Write-Json $journal $state
    } catch {
        $failure = $_
        if ((Test-Path -LiteralPath $displaced) -and (Test-Path -LiteralPath $Workbook) -and
            (Hash $displaced) -ceq $ExpectedBase -and (Hash $Workbook) -ceq $ExpectedCandidate -and
            (Hash $Backup) -ceq $ExpectedBase) {
            $rollback = Join-Path $run 'rollback.xlsm'
            [IO.File]::Copy($Backup,$rollback,$false)
            if ((Hash $rollback) -cne $ExpectedBase) { throw 'Rollback copy failed verification' }
            $state.Stage = 'RollingBack'
            Write-Json $journal $state
            $removed = Join-Path $run 'failed-install.xlsm'
            [IO.File]::Move($Workbook,$removed)
            # Both moves refuse to overwrite a concurrently recreated target.
            if ((Hash $removed) -ceq $ExpectedCandidate) {
                [IO.File]::Move($rollback,$Workbook)
                if ((Hash $Workbook) -cne $ExpectedBase) { throw 'Rollback verification conflict' }
                $state.Stage = 'RolledBack'
            } else {
                [IO.File]::Move($removed,$Workbook)
                $state.Stage = 'Conflict'
            }
        } else { $state.Stage = 'Conflict' }
        Write-Json $journal $state
        throw $failure
    }
}
function Assert-InRepo([string]$Path) {
    if (-not $Path.StartsWith($repo + [IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase)) {
        throw "Path must be within the repository: $Path"
    }
    $current = $Path
    while ($current -ne $repo) {
        $part = Get-Item -LiteralPath $current -Force
        if ($part.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Reparse point: $current" }
        $current = Split-Path -Parent $current
    }
}

$report = [ordered]@{ Status='Failed'; Stage='Initialization'; Workbook=$null; Before=$null; After=$null;
    Plan=$null; StructureApproval=$null; Actions=@(); Unchanged=@(); WorkbookOnly=@(); OutsideSelection=@(); Backup=$null;
    Compilation=$null; Error=$null; Limitations=@('Form comparison covers selected stable COM properties',
    'FRX hashes and VBA cache sizes are not acceptance criteria','No VBA procedures are executed') }
$run = $null
$mutex = $null
$hasMutex = $false
try {
    if (-not $Workbook) {
        $defaultName = -join ([char[]](0x421,0x432,0x43E,0x434,0x43D,0x430,0x44F))
        $Workbook = Join-Path $repo ($defaultName + '.xlsm')
    }
    if (-not $SourceRoot) { $SourceRoot = Join-Path $repo 'VBA_Export' }
    $Workbook = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Workbook)
    if ([IO.File]::Exists($Workbook)) { Assert-InRepo $Workbook }
    else {
        $parent = Split-Path -Parent $Workbook
        if ($parent -ine $repo) { Assert-InRepo $parent }
    }
    if ([IO.Path]::GetExtension($Workbook) -ine '.xlsm') { throw 'Target must be an XLSM file' }
    $report.Workbook = $Workbook
    $mutex = [Threading.Mutex]::new($false,('Local\VbaSync-' + (TextHash $Workbook.ToUpperInvariant())))
    try { $hasMutex = $mutex.WaitOne(0) }
    catch [Threading.AbandonedMutexException] { $hasMutex = $true }
    if (-not $hasMutex) { throw 'Another synchronization is already using this workbook' }
    $storage = Join-Path $repo '.vba-sync-private'
    if (-not (Test-Path -LiteralPath $storage)) {
        [void](New-Item -ItemType Directory -Path $storage)
        [IO.File]::WriteAllText((Join-Path $storage '.gitignore'),"*`n",$utf8)
    }
    Assert-InRepo $storage
    $gitCommand = Get-Command git.exe -CommandType Application -ErrorAction SilentlyContinue
    $git = if ($null -ne $gitCommand) { $gitCommand.Source } else { Join-Path $env:ProgramFiles 'Git\cmd\git.exe' }
    if (-not (Test-Path -LiteralPath $git -PathType Leaf)) { throw 'Git executable not found' }
    foreach ($probe in '.vba-sync-private/probe.xlsm','.vba-sync-private/run/job.json','.vba-sync-private/run/stage.txt','.vba-sync-private/run/module.bas') {
        & $git -C $repo check-ignore -q -- $probe
        if ($LASTEXITCODE -ne 0) { throw "Private storage is not ignored by Git: $probe" }
    }
    $tracked = @(& $git -C $repo ls-files -- '.vba-sync-private')
    if ($LASTEXITCODE -ne 0 -or $tracked.Count) { throw 'Private storage contains tracked paths or Git check failed' }
    $run = (New-Item -ItemType Directory -Path (Join-Path $storage ([guid]::NewGuid()))).FullName
    if ($Workbook.StartsWith($storage + '\',[StringComparison]::OrdinalIgnoreCase) -and
        (Split-Path -Leaf $Workbook) -in @('backup.xlsm','displaced.xlsm','failed-install.xlsm','rollback.xlsm','verified.xlsm','recovery.xlsm','candidate.xlsm')) {
        throw 'Reserved transaction file cannot be a synchronization target'
    }
    $pending = @(foreach ($entry in Get-ChildItem -LiteralPath $storage -Directory) {
        $record = Join-Path $entry.FullName 'transaction.json'
        if ([IO.File]::Exists($record)) {
            $prior = Read-Json $record
            if ($prior.Workbook -ieq $Workbook -and $prior.Stage -notin @('Installed','RolledBack','Resolved','Aborted')) {
                $record
            }
        }
    })
    $report.Pending = $pending
    if ($pending.Count) {
        Write-Warning ("Unfinished operation. Inspect target, backup and displaced files: " + ($pending -join ', '))
        if ($Apply -and -not $RestoreBackup -and -not $KeepCurrent) { throw 'Resolve the conflict through an explicitly approved restore' }
    }
    $report.Before = if ([IO.File]::Exists($Workbook)) { Hash $Workbook } else { 'MISSING' }
    $pendingState = @($pending | Sort-Object | ForEach-Object { "$_ $(Hash $_)" }) -join '|'
    if ($KeepCurrent) {
        if ($RestoreBackup -or $Component -or $StructureManifest -or -not $pending.Count -or $report.Before -eq 'MISSING') {
            throw 'KeepCurrent requires an existing target and unfinished transaction'
        }
        $report.Plan = TextHash ("KeepCurrent|$Workbook|$($report.Before)|$pendingState")
        "Keep current target SHA256 $($report.Before). Plan: $($report.Plan)"
        if ($Apply) {
            if ($ConfirmPlan -cne $report.Plan -or (Hash $Workbook) -cne $report.Before) { throw 'Review current target and pending transactions first' }
            foreach ($record in $pending) {
                $prior = Read-Json $record
                $prior.Stage = 'Resolved'
                Write-Json $record $prior
            }
            $report.Status = 'CurrentRetained'
        } else { $report.Status = 'Diagnostic' }
        return
    }
    if ($report.Before -eq 'MISSING' -and -not $RestoreBackup) { throw "Target missing. Inspect transaction records: $pending" }
    if ($RestoreBackup) {
        $report.Stage = 'Restore'
        if ($StructureManifest -or $Component -or $ConfirmStructure) { throw 'Structure/selection options do not apply to restore' }
        $restore = (Get-Item -LiteralPath $RestoreBackup).FullName
        Assert-InRepo $restore
        if (-not $restore.StartsWith($storage + '\',[StringComparison]::OrdinalIgnoreCase) -or
            (Split-Path -Leaf $restore) -cne 'backup.xlsm') { throw 'Specify a backup.xlsm created by this tool' }
        $passport = Join-Path (Split-Path -Parent $restore) 'passport.json'
        if (-not [IO.File]::Exists($passport)) { $passport = Join-Path (Split-Path -Parent $restore) 'report.json' }
        $historic = Read-Json $passport
        $restoreHash = Hash $restore
        if ($historic.Workbook -ine $Workbook -or $historic.Before -cne $restoreHash) { throw 'Backup report or hash does not match target' }
        $report.Plan = TextHash ("Restore`n$Workbook`n$($report.Before)`n$restore`n$restoreHash|$pendingState")
        "Restore $Workbook from $restore"
        "Plan: $($report.Plan)"
        if ($Apply) {
            if ($ConfirmPlan -cne $report.Plan) { throw 'Explicit matching restore plan required' }
            if ($report.Before -eq 'MISSING') {
                $recovered = Join-Path $run 'recovery.xlsm'
                [IO.File]::Copy($restore,$recovered,$false)
                if ((Hash $recovered) -cne $restoreHash) { throw 'Recovery copy mismatch' }
                [IO.File]::Move($recovered,$Workbook)
                if ((Hash $Workbook) -cne $restoreHash) { throw 'Recovered target differs' }
            } else {
            Assert-Replaceable $Workbook
            $report.Backup = Join-Path $run 'backup.xlsm'
            [IO.File]::Copy($Workbook,$report.Backup,$false)
        if ((Hash $report.Backup) -cne $report.Before) { throw 'Backup hash differs' }
        Write-Json (Join-Path $run 'passport.json') @{ Workbook=$Workbook; Before=$report.Before; Backup=$report.Backup }
            $candidate = Join-Path $run 'candidate.xlsm'
            [IO.File]::Copy($restore,$candidate,$false)
            Install-Verified $candidate $report.Before $restoreHash $report.Backup
            }
            foreach ($record in $pending) {
                $prior = Read-Json $record
                $prior.Stage = 'Resolved'
                Write-Json $record $prior
            }
            $report.Status = 'Restored'
        } else { $report.Status = 'Diagnostic' }
        return
    }
    $report.Stage = 'Planning'
    $SourceRoot = (Get-Item -LiteralPath $SourceRoot).FullName
    Assert-InRepo $SourceRoot
    foreach ($folder in 'Modules','Forms','Sheets') { Assert-InRepo (Join-Path $SourceRoot $folder) }
    $sources = Index-Components @(Read-Sources)
    $structure = @(Read-Structure)
    if ($Apply) { Assert-Replaceable $Workbook }
    $baseline = Invoke-Excel 'Read' $Workbook
    if ((Hash $Workbook) -cne $report.Before) { throw 'Workbook changed during diagnostic read' }
    $report.Forms = @($baseline.Components | Where-Object Type -eq 3 | Select-Object Name,Design)
    $original = Index-Components $baseline.Components
    $expected = Index-Components $baseline.Components
    $reserved = @{}
    $actions = @()
    foreach ($item in $structure) {
        $name = $item.Name
        if ($item.Kind -in @('Remove','Rename') -and $sources.ContainsKey($name)) { throw "Remove the obsolete source from SourceRoot first: $name" }
        if ($item.Kind -eq 'Rename' -and -not $sources.ContainsKey($item.NewName)) { throw "Rename the source file and its header first" }
        if ($Component -and $name -notin $Component) { throw "Structural operation falls outside selection: $name" }
        if (-not $original.ContainsKey($name) -or -not [string]::Equals($original[$name].Name,$name,[StringComparison]::Ordinal) -or
            $original[$name].Type -ne 1 -or $reserved.ContainsKey($name)) {
            throw "Structural changes require a unique existing standard module: $name"
        }
        if ($item.Kind -eq 'Replace' -and $original[$name].Attributes) { throw "Replacement would discard hidden attributes: $name" }
        $reserved[$name] = $true
        $newName = $null
        $oldCode = $original[$name].Code
        $wanted = ''
        if ($item.Kind -eq 'Rename') {
            $newName = [string]$item.NewName
            if ($original.ContainsKey($newName) -or $reserved.ContainsKey($newName)) { throw "Rename destination exists: $newName" }
            $reserved[$newName] = $true
            $expected.Remove($name)
            $wanted = $oldCode
            if ($sources.ContainsKey($newName) -and ($sources[$newName].Type -ne 1 -or
                -not [string]::Equals($sources[$newName].Name,$newName,[StringComparison]::Ordinal) -or -not [string]::Equals($sources[$newName].Code,$oldCode,[StringComparison]::Ordinal))) {
                throw "Rename destination source differs from existing code: $newName"
            }
            $expected[$newName] = [pscustomobject]@{ Name=$newName; Type=1; Code=$wanted; Attributes=$original[$name].Attributes; Design=$null }
        } elseif ($item.Kind -eq 'Remove') { $expected.Remove($name) }
        else {
            if (-not $sources.ContainsKey($name) -or $sources[$name].Type -ne 1 -or -not [string]::Equals($sources[$name].Name,$name,[StringComparison]::Ordinal)) { throw "Replacement source missing: $name" }
            $wanted = $sources[$name].Code
            $expected[$name] = [pscustomobject]@{ Name=$name; Type=1; Code=$wanted; Attributes=$original[$name].Attributes; Design=$null }
        }
        $actions += [pscustomobject]@{ Kind=$item.Kind; Name=$name; NewName=$newName; Code=$wanted;
            Diff=@(Show-Diff $oldCode $wanted); Justification=$item }
    }
    foreach ($name in $Component) {
        if (-not $sources.ContainsKey($name) -and -not $reserved.ContainsKey($name)) { throw "Selected source not found: $name" }
    }
    foreach ($name in @($original.Keys | Sort-Object)) {
        if (-not $sources.ContainsKey($name)) { $report.WorkbookOnly += $name }
    }
    foreach ($name in @($sources.Keys | Sort-Object)) {
        $source = $sources[$name]
        if ($Component -and $name -notin $Component) { $report.OutsideSelection += $name; continue }
        if ($reserved.ContainsKey($name)) { continue }
        $current = $original[$name]
        if ($null -ne $current) {
            if (-not [string]::Equals($current.Name,$name,[StringComparison]::Ordinal) -or $current.Type -ne $source.Type) { throw "Component name/type mismatch: $name" }
            if ([string]::Equals($current.Code,$source.Code,[StringComparison]::Ordinal)) { $report.Unchanged += $name; continue }
            $kind = 'Update'
            $oldCode = $current.Code
            $design = $current.Design
        } else {
            if ($source.Type -ne 1) { throw "Only standard modules can be added: $name" }
            $kind = 'Add'
            $oldCode = ''
            $design = $null
        }
        $expected[$name] = [pscustomobject]@{ Name=$name; Type=$source.Type; Code=$source.Code; Attributes=$(if ($current) { $current.Attributes }); Design=$design }
        $actions += [pscustomobject]@{ Kind=$kind; Name=$name; Code=$source.Code; Diff=@(Show-Diff $oldCode $source.Code) }
    }
    foreach ($action in $actions) {
        if ($action.Kind -notin @('Remove','Rename','Replace')) { continue }
        $references = @(foreach ($part in $expected.Values) {
            $number = 0
            foreach ($line in ($part.Code -split '\r\n')) {
                $number++
                if ($line -match ('(?i)(?<![\w])' + [regex]::Escape($action.Name) + '(?![\w])') -or
                    $line -match '(?i)\b(OnAction|Application\.Run|CallByName|OnTime|OnKey)\b') {
                    "$($part.Name):$number $line"
                }
            }
        })
        $action | Add-Member -NotePropertyName References -NotePropertyValue @($references | Sort-Object)
        if ($references.Count -and ($null -eq $action.Justification.PSObject.Properties['ReferenceReview'] -or
            [string]::IsNullOrWhiteSpace($action.Justification.ReferenceReview))) {
            $references | Write-Host
            if ($Apply) { throw 'Add ReferenceReview to the structural manifest and review the revised plan' }
        }
        $action.References | Write-Host
    }
    $sourceHashes = @($sources.Keys | Sort-Object | ForEach-Object {
        @($_,$sources[$_].Type,$sources[$_].Digest) -join ':'
    })
    $planData = [ordered]@{ Workbook=$Workbook; Before=$report.Before; Source=$SourceRoot;
        Selection=@($Component | Sort-Object); SourceHashes=$sourceHashes; Actions=$actions }
    $report.Plan = TextHash (ConvertTo-Json $planData -Depth 20 -Compress)
    if ($structure.Count) {
        $report.StructureApproval = TextHash ("Structure approval`n" + $report.Plan)
    }
    $report.Actions = $actions
    "Unchanged: $($report.Unchanged.Count); workbook only: $($report.WorkbookOnly -join ', '); outside selection: $($report.OutsideSelection.Count)"
    foreach ($action in $actions) {
        "$($action.Kind) $($action.Name)"
        $action.Diff
        if ($action.PSObject.Properties['Justification']) { ConvertTo-Json $action.Justification -Depth 10 }
    }
    "Plan: $($report.Plan)"
    if ($report.StructureApproval) { "Structure: $($report.StructureApproval)" }
    if (-not $Apply) { $report.Status = 'Diagnostic'; return }
    if (-not $actions.Count) { $report.Status = 'NoChanges'; return }
    if ($ConfirmPlan -cne $report.Plan) { throw 'Explicit matching plan required; review differences from Excel before approving' }
    if ($structure.Count -and $ConfirmStructure -cne $report.StructureApproval) { throw 'Separate structural confirmation required' }
    $report.Forms = @($baseline.Components | Where-Object Type -eq 3 | Select-Object Name,Design)
    $report.Stage = 'Creating backup'
    $report.Backup = Join-Path $run 'backup.xlsm'
    $candidate = Join-Path $run 'candidate.xlsm'
    [IO.File]::Copy($Workbook,$report.Backup,$false)
        if ((Hash $report.Backup) -cne $report.Before) { throw 'Backup hash differs' }
        Write-Json (Join-Path $run 'passport.json') @{ Workbook=$Workbook; Before=$report.Before; Backup=$report.Backup }
    [IO.File]::Copy($report.Backup,$candidate,$false)
    if ((Hash $report.Backup) -cne $report.Before -or (Hash $candidate) -cne $report.Before) { throw 'Backup or copy hash mismatch' }
    Write-Json (Join-Path $run 'transaction.json') @{Workbook=$Workbook; Before=$report.Before; Stage='Preparing'}
    $report.Stage = 'Editing and compiling working copy'
    $edited = Invoke-Excel 'Edit' $candidate $actions
    $report.Compilation = $edited.Compilation
    Compare-Project $expected (Index-Components $edited.Components)
    $report.Stage = 'Verifying saved working copy'
    $candidateHash = Hash $candidate
    $saved = Invoke-Excel 'Read' $candidate
    Compare-Project $expected (Index-Components $saved.Components)
    Assert-Package $report.Backup $candidate
    $currentSources = Index-Components @(Read-Sources)
    $now = @($currentSources.Keys | Sort-Object | ForEach-Object {
        @($_,$currentSources[$_].Type,$currentSources[$_].Digest) -join ':'
    })
    if (($sourceHashes -join "`n") -cne ($now -join "`n")) { throw 'Sources changed during synchronization' }
    $report.Stage = 'Installing verified workbook'
    Install-Verified $candidate $report.Before $candidateHash $report.Backup
    $report.Status = 'Applied'
    $report.Compilation
} catch {
    $report.Error = $_.Exception.Message
    if ($report.Stage -eq 'Editing and compiling working copy' -and $report.Error -match '(?i)compil') {
        $report.Compilation = if ($report.Error -match 'Compiler error reported by VBE') { 'CompilerError' } else { 'Indeterminate' }
    }
    if ($run -and $report.Stage -in @('Editing and compiling working copy','Verifying saved working copy')) {
        try { Write-Json (Join-Path $run 'transaction.json') @{Workbook=$Workbook; Before=$report.Before; Stage='Aborted'} }
        catch { [Console]::Error.WriteLine("Journal update failed: $_") }
    }
    [Console]::Error.WriteLine($report.Error)
    exit 1
} finally {
    try {
        if ($Workbook -and (Test-Path -LiteralPath $Workbook -PathType Leaf)) {
            try { $report.After = Hash $Workbook } catch { $report.After = 'Unavailable' }
        }
        if ($run) {
            $path = Join-Path $run 'report.json'
            try { Write-Json $path $report; "Report: $path" }
            catch { [Console]::Error.WriteLine("Report write failed: $_; operation status=$($report.Status); directory=$run")
                if ($report.Status -ne 'Failed') { exit 2 }
            }
        }
        "Status: $($report.Status)"
    } finally {
        if ($hasMutex) { $mutex.ReleaseMutex() }
        if ($mutex) { $mutex.Dispose() }
    }
}
