# Integration test. Imports a synthetic standard module into a fresh test copy.
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$storage = Join-Path $repo '.vba-sync-private'
$fixture = (New-Item -ItemType Directory -Path (Join-Path $storage ([guid]::NewGuid()))).FullName
$target = Join-Path $fixture 'test.xlsm'
$source = Join-Path $fixture 'source'
foreach ($folder in 'Modules','Forms','Sheets') { [void][IO.Directory]::CreateDirectory((Join-Path $source $folder)) }
$original = @(Get-ChildItem -LiteralPath $repo -Filter '*.xlsm' -File | Where-Object { $_.Name -notlike '*_*' })
if ($original.Count -ne 1) { throw 'Expected one source workbook' }
[IO.File]::Copy($original[0].FullName,$target)
$body = @'
Option Explicit
Private Const FirstValue As Long = 1
Public Function Retained() As Long
Attribute Retained.VB_Description = "Fixture metadata"
    Retained = FirstValue
End Function
Private Sub LastProcedure()
    Dim oldValue As Long
End Sub
'@
$file = Join-Path $fixture 'modAttrFixture.bas'
[IO.File]::WriteAllText($file,('Attribute VB_Name = "modAttrFixture"' + [Environment]::NewLine + $body),[Text.Encoding]::ASCII)
$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$app = New-Object -ComObject Excel.Application
$books = $book = $project = $components = $item = $null
$owns = $false
try {
    $new = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $existing })
    if ($new.Count -ne 1) { throw 'Test instance ownership uncertain' }
    $owns = $true
    $app.EnableEvents=$false
    $app.AutomationSecurity=3
    $app.DisplayAlerts=$false
    $books=$app.Workbooks
    $book=$books.Open($target,0,$false)
    $project=$book.VBProject
    $components=$project.VBComponents
    $item=$components.Import($file)
    $book.Save()
} finally {
    try { if ($book) { $book.Close($false) } }
    finally {
        if ($owns) { $app.Quit() }
        foreach ($obj in $item,$components,$project,$book,$books,$app) {
            if ($null -ne $obj) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }
        }
    }
}
$text = [regex]::Replace($body,'(?m)^Attribute [^\n]*\n','').Replace('Long = 1','Long = 2').Replace('oldValue','newValue')
$bar='='*78
$header=@($bar,'COMPONENT: modAttrFixture   TYPE: Module',$bar) -join [Environment]::NewLine
[IO.File]::WriteAllText((Join-Path $source 'Modules\modAttrFixture.txt'),($header+[Environment]::NewLine+$text),[Text.UTF8Encoding]::new($false))
$scriptPath=Join-Path $repo 'Tools\Sync-Vba.ps1'
$argsForTest=@{ Workbook=$target; SourceRoot=$source; Component='modAttrFixture' }
$plan=@(& $scriptPath @argsForTest)
$token=($plan | Where-Object { $_ -match '^Plan: ' }).Substring(6)
$output=@(& $scriptPath @argsForTest -Apply -ConfirmPlan $token)
$line=$output | Where-Object { $_ -match '^Report: ' }
if (-not $line) { throw 'No apply report' }
$directory=Split-Path -Parent $line.Substring(8)
$exports=@(Get-ChildItem -LiteralPath $directory -Recurse -Filter modAttrFixture.bas)
if ($exports.Count -ne 3) { throw 'Expected original, modified and reopened module exports' }
foreach ($entry in $exports) {
    if ([IO.File]::ReadAllText($entry.FullName) -notmatch 'Attribute Retained\.VB_Description = "Fixture metadata"') {
        throw 'Exported hidden attribute lost'
    }
}
"PASS: VB_Description retained across two disjoint edits and reopen. Report: $directory"
