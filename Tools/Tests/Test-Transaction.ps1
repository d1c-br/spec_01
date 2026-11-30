# Run from Windows PowerShell. Exercises the real install logic on isolated copies.
param([ValidateSet('Suite','Conflict','Crash','Rollback','BadBackup')][string]$Case='Suite',[string]$Fixture)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$tool = Join-Path $repo 'Tools\Sync-Vba.ps1'
$tokens=$null
$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseFile($tool,[ref]$tokens,[ref]$errors)
if ($errors.Count) { throw $errors[0] }
$utf8=[Text.UTF8Encoding]::new($false,$true)
foreach ($name in 'TextHash','Write-Json','Read-Json','Assert-Replaceable','Install-Verified','Package-Signatures','Assert-Package','Compare-Project') {
    $node=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name},$false)
    . ([scriptblock]::Create($node.Extent.Text))
}
function Digest($path) { (Get-FileHash -LiteralPath $path).Hash }
if ($Case -eq 'Suite') {
    $source = @(Get-ChildItem -LiteralPath $repo -File -Filter '*.xlsm' | Where-Object { $_.Name -notlike '*_*' })
    if ($source.Count -ne 1) { throw 'Expected one source workbook' }
    $storage=Join-Path $repo '.vba-sync-private'
    foreach ($scenario in 'Conflict','Crash','Rollback','BadBackup') {
        $folder=(New-Item -ItemType Directory -Path (Join-Path $storage ([guid]::NewGuid()))).FullName
        foreach ($name in 'target.xlsm','candidate.xlsm','backup.xlsm') {
            [IO.File]::Copy($source[0].FullName,(Join-Path $folder $name))
        }
        $candidate=Join-Path $folder 'candidate.xlsm'
        # A ZIP archive comment changes the byte fingerprint without editing a worksheet.
        $bytes=[IO.File]::ReadAllBytes($candidate)
        if ($bytes[-2] -ne 0 -or $bytes[-1] -ne 0) { throw 'Unexpected ZIP comment' }
        $bytes[$bytes.Length-2]=1
        [IO.File]::WriteAllBytes($candidate,([byte[]]($bytes + 65)))
        $original=Digest $source[0].FullName
        $wanted=Digest $candidate
        & powershell.exe -NoProfile -File $PSCommandPath -Case $scenario -Fixture $folder
        if ($scenario -ne 'Crash' -and $LASTEXITCODE -ne 0) { throw "Failed: $scenario" }
        $actual=Digest (Join-Path $folder 'target.xlsm')
        switch ($scenario) {
            'Conflict' { if ($actual -cne (Digest (Join-Path $folder 'owner-copy.xlsm'))) { throw 'Owner edit lost' } }
            'Crash' { if ($actual -cne $wanted -or (Read-Json (Join-Path $folder 'transaction.json')).Stage -ne 'Installing') { throw 'Missing crash evidence' } }
            default { if ($actual -cne $original) { throw "Original lost: $scenario" } }
        }
        "PASS $scenario $folder"
    }
    return
}
$run=(Get-Item -LiteralPath $Fixture).FullName
if (-not $run.StartsWith((Join-Path $repo '.vba-sync-private\'),[StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe test path' }
$Workbook=Join-Path $run 'target.xlsm'
$candidate=Join-Path $run 'candidate.xlsm'
$backup=Join-Path $run 'backup.xlsm'
$initial=Digest $Workbook
$wanted=Digest $candidate
$script:injected=$false
function Hash($path) {
    if ($path -eq $Workbook -and -not $script:injected -and [IO.File]::Exists((Join-Path $run 'displaced.xlsm'))) {
        $script:injected=$true
        switch ($Case) {
            'Crash' { [Diagnostics.Process]::GetCurrentProcess().Kill() }
            'Conflict' {
                $bytes=[IO.File]::ReadAllBytes($path)
                $bytes[$bytes.Length-1]=66
                [IO.File]::WriteAllBytes($path,$bytes)
                [IO.File]::Copy($path,(Join-Path $run 'owner-copy.xlsm'))
            }
            'Rollback' { throw 'Injected post-replacement read failure' }
        }
    }
    Digest $path
}
if ($Case -eq 'BadBackup') { [IO.File]::WriteAllText($backup,'damaged fixture') }
try { Install-Verified $candidate $initial $wanted $backup }
catch {
    if ($Case -eq 'BadBackup' -and $_.Exception.Message -match 'backup or candidate changed') { return }
    if ($script:injected -and $Case -in @('Conflict','Rollback')) { return }
    throw
}
throw 'Expected failure was not observed'
