# Exercise the public recovery and consent entry points without opening Excel.
$ErrorActionPreference='Stop'
$repo=Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$tool=Join-Path $repo 'Tools\Sync-Vba.ps1'
$folder=(New-Item -ItemType Directory -Path (Join-Path $repo ('.vba-sync-private\'+[guid]::NewGuid()))).FullName
$book=Join-Path $folder 'test.xlsm'
$backup=Join-Path $folder 'backup.xlsm'
$original=@(Get-ChildItem $repo -File -Filter '*.xlsm' | Where-Object Name -notlike '*_*')
if ($original.Count -ne 1) { throw 'Expected one source workbook' }
[IO.File]::Copy($original[0].FullName,$backup)
[IO.File]::Copy($backup,$book)
$digest=(Get-FileHash $backup).Hash
$journal=Join-Path $folder 'transaction.json'
$record=@{ Workbook=$book; Before=$digest; Stage='Installing' }
[IO.File]::WriteAllText((Join-Path $folder 'passport.json'),(ConvertTo-Json $record))
[IO.File]::WriteAllText($journal,(ConvertTo-Json $record))
function Run($arguments,$expected) {
    $ErrorActionPreference='Continue'
    $out=@(& powershell.exe -NoProfile -File $tool -Workbook $book @arguments 2>&1 | ForEach-Object { "$_" })
    if ($LASTEXITCODE -ne $expected) { throw ($out -join [Environment]::NewLine) }
    return $out
}
$blocked=Run @('-Apply') 1
if (($blocked -join ' ') -notmatch 'Unfinished operation') { throw 'Unfinished operation missed' }
$plan=Run @('-KeepCurrent') 0
$token=[regex]::Match(($plan -join ' '),'Plan: ([0-9A-F]{64})').Groups[1].Value
$kept=Run @('-KeepCurrent','-Apply','-ConfirmPlan',$token) 0
if ((Get-FileHash $book).Hash -cne $digest -or ($kept -join ' ') -notmatch 'CurrentRetained') { throw 'KeepCurrent failed' }
[IO.File]::WriteAllText($journal,(ConvertTo-Json $record))
[IO.File]::Move($book,(Join-Path $folder 'quarantined.xlsm'))
$plan=Run @('-RestoreBackup',$backup) 0
$token=[regex]::Match(($plan -join ' '),'Plan: ([0-9A-F]{64})').Groups[1].Value
$restored=Run @('-RestoreBackup',$backup,'-Apply','-ConfirmPlan',$token) 0
if ((Get-FileHash $book).Hash -cne $digest -or ($restored -join ' ') -notmatch 'Restored') { throw 'Missing target recovery failed' }
$book=$backup
$denied=Run @() 1
if (($denied -join ' ') -notmatch 'Reserved transaction') { throw 'Backup accepted as target' }
"PASS: discovery, retained owner version, recovery without target/report, backup target exclusion"
