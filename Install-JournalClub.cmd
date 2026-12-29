@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "RJC_HOME=%~dp0"
set "PSModulePath=%SystemRoot%\System32\WindowsPowerShell\v1.0\Modules"
set "RJC_CHECK=0"
if /I "%~1"=="/check" set "RJC_CHECK=1"
echo Research Journal Club  /  Windows  /  v4
echo This local installer never overwrites an existing skill.
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -NonInteractive -Command ^
  "$ErrorActionPreference='Stop'; try {" ^
  "$n='research-journal-club'; $zip=Join-Path $env:RJC_HOME ($n+'.zip');" ^
  "$root=Join-Path $HOME '.agents\skills'; $dst=Join-Path $root $n;" ^
  "$files='agents/openai.yaml references/plan.md references/production.md references/reading.md scripts/audit.py scripts/check-panels.mjs scripts/deck.py scripts/journal.py scripts/paper.py scripts/preview.py scripts/render.mjs SKILL.md'.Split(' ');" ^
  "$expected='6FC29BC61EDC9FADA9EE00B2074CBD050DF37AE9F57EDE19382F9F508089991C';" ^
  "function Get-RjcHash([string]$p){$hash=[Security.Cryptography.SHA256]::Create(); try{return [BitConverter]::ToString($hash.ComputeHash([IO.File]::ReadAllBytes($p))).Replace('-','')}finally{$hash.Dispose()} }" ^
  "function Test-PackageFiles([string]$folder) {" ^
  "$sum=''; foreach($f in $files){$path=Join-Path $folder $f; if(!(Test-Path -LiteralPath $path -PathType Leaf)){return $false}; $sum+=(Get-RjcHash $path)};" ^
  "$h=[Security.Cryptography.SHA256]::Create(); try{return ([BitConverter]::ToString($h.ComputeHash([Text.Encoding]::ASCII.GetBytes($sum))).Replace('-','') -eq $expected)}finally{$h.Dispose()} }" ^
  "if(!(Test-Path -LiteralPath $zip -PathType Leaf)){throw 'Keep research-journal-club.zip beside this installer.'};" ^
  "if((Get-RjcHash $zip) -ne 'BF86E60C92B0FE5E01B29FE511ABFA3BD3CB4086765178AA4F57D9FF037C6334'){throw 'ZIP checksum failed. Use the matching original ZIP and installer.'};" ^
  "Write-Host '[OK] ZIP verified.'; Write-Host 'Destination' $dst;" ^
  "if(Test-Path -LiteralPath $root){" ^
  "foreach($dir in (Get-ChildItem -LiteralPath $root -Force)){" ^
  "if($dir.Name -eq $n){if(!(Test-PackageFiles $dst)){throw 'A different copy exists. Back it up outside the skills folder before installing. No files changed.'}; Write-Host '[OK] This version is already present. All 12 files verified.'; exit 0};" ^
  "if($dir.PSIsContainer){$md=Join-Path $dir.FullName 'SKILL.md';" ^
  "if((Test-Path -LiteralPath $md -PathType Leaf) -and ((Get-Content -LiteralPath $md -TotalCount 12 -Encoding UTF8) -match '^\s*name:\s*[\x22\x27]?research-journal-club[\x22\x27]?\s*$')){throw ('Skill name already in use at '+$dir.FullName+'. No files changed.')} } } }" ^
  "if($env:RJC_CHECK -eq '1'){Write-Host '[OK] Preflight passed. No files changed.'; exit 0};" ^
  "Add-Type -AssemblyName System.IO.Compression.FileSystem;" ^
  "[void][IO.Directory]::CreateDirectory($root); $base=[IO.Path]::GetFullPath($root);" ^
  "$tmp=Join-Path $base ('.rjc-'+[guid]::NewGuid().ToString('N')); if(Test-Path -LiteralPath $tmp){throw 'Staging area already exists.'};" ^
  "[IO.Compression.ZipFile]::ExtractToDirectory($zip,$tmp); $src=Join-Path $tmp $n;" ^
  "if(!(Test-PackageFiles $src)){throw 'Content verification failed.'};" ^
  "if(([IO.Path]::GetDirectoryName($src) -ne $tmp) -or ([IO.Path]::GetDirectoryName($tmp) -ne $base) -or ([IO.Path]::GetDirectoryName($dst) -ne $base) -or (Test-Path -LiteralPath $dst)){throw 'Destination changed. Stopping.'};" ^
  "[IO.Directory]::Move($src,$dst); [IO.Directory]::Delete($tmp,$false);" ^
  "if(!(Test-PackageFiles $dst)){throw 'Final verification failed.'};" ^
  "Write-Host '[OK] Installed locally. All 12 files verified.'; exit 0" ^
  "}catch{Write-Host ('[STOP] '+$_.Exception.Message); exit 1}"
set "RJC_EXIT=%ERRORLEVEL%"
if "%RJC_CHECK%"=="0" pause
exit /b %RJC_EXIT%
