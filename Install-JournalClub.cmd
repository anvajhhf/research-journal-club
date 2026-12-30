@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "RJC_INSTALLER=%~f0"
set "PSModulePath=%SystemRoot%\System32\WindowsPowerShell\v1.0\Modules"
set "RJC_MODE=install"
if /i "%~1"=="/check" set "RJC_MODE=check"
if /i "%~1"=="/quiet" set "RJC_MODE=quiet"
if not "%~2"=="" goto usage
if not "%~1"=="" if "%RJC_MODE%"=="install" goto usage
echo Research Journal Club  /  Windows  /  v8.1
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -NonInteractive -Command "$ErrorActionPreference='Stop'; $parts=[IO.File]::ReadAllText($env:RJC_INSTALLER) -split '(?m)^# RJC_V8_1_PS\r?$',2; if($parts.Count -ne 2){exit 1}; & ([scriptblock]::Create($parts[1]))"
set "RJC_EXIT=%ERRORLEVEL%"
if "%RJC_MODE%"=="install" pause
exit /b %RJC_EXIT%
:usage
echo Usage: Install-JournalClub.cmd [/check ^| /quiet]
exit /b 2
# RJC_V8_1_PS
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$name = 'research-journal-club'
$expectedZip = '913937A95DE3BEA46E2E3CF5939144ECD86E01D66F2AB8402C167892D7570389'
# Relative path => exact SHA256 of the original v4, v5, v6, v7, v8 and new v8.1 files.
$files = [ordered]@{
    'agents/openai.yaml' = @('01279A82B98C1CBFF74915714D2A4B951AB8CB48409FD0EE4E10195A08202E05', '227AE025A05C527B0CD62D205B02E046364BFD80C1580430D479EE74336B4DB2', '227AE025A05C527B0CD62D205B02E046364BFD80C1580430D479EE74336B4DB2', '227AE025A05C527B0CD62D205B02E046364BFD80C1580430D479EE74336B4DB2', '227AE025A05C527B0CD62D205B02E046364BFD80C1580430D479EE74336B4DB2', '227AE025A05C527B0CD62D205B02E046364BFD80C1580430D479EE74336B4DB2')
    'references/plan.md' = @('E5D76B3E2EF4A59EC4908CD3ACEA3FDDBEA7554F7FA5580EDD4230E95526E005', '19DFCDEBC9EB08634C130E05E5ED3D54D61EF341011CE0F41AB39A30D91B0CF2', 'FF258416B00B72F12111FFF70738CB26ABDE4805232E973839D95D8D17EBBFC5', 'B5E60FDEEDCE08E614890BF62A22808878859F81BCD0A40C5617756F377EC1E6', '7733705FAF51C5E2D84FFE156F875019005245C4AA277DC26108462EAE942FBE', '7733705FAF51C5E2D84FFE156F875019005245C4AA277DC26108462EAE942FBE')
    'references/production.md' = @('B3943C87B049626FFCE59D6B36EBC6D7FB67535578F6BB7CF6ABCB81FE134F3C', '6B51CB7577D66C27B5BBC05C8BAC5A39393B767763E1109A928C9C00576AB051', '202CF98D73B556B2183E5B60654A71F185EB5F147F966FD1477295AF01DD5E91', '34C01C6D748E23EEF4D654C712796C90061256F8252BC83128A07AB2B6FFEAF2', '573217E1F7D991A603A0057D05E3C4CEC9CC5791701E0F914CA2AE0B773C2109', '4ECC399F91DC901CF73E658490905C41A9EC20072EE11B6D533588F62BB7D209')
    'references/reading.md' = @('1E31C23DF098421D3081CBA7001062FA57C714E2BD566876EEE7B83B02DF7525', 'FCCA4BBB2EB93432615792A83B974B8BCA66A1DE2965815E54CECA71F14E136D', '2D274A30F2DDEF4F862B795120FE0E6643B5C84BCBE54C994603D5AA0CE286A2', '2D274A30F2DDEF4F862B795120FE0E6643B5C84BCBE54C994603D5AA0CE286A2', '5D0C13A5533A1610F47C663814C00F37C3C1C8B99B435D746B0599A0769FC46A', '5D0C13A5533A1610F47C663814C00F37C3C1C8B99B435D746B0599A0769FC46A')
    'scripts/audit.py' = @('4BD964CAFE1B1499ABD549621FF88D8ABD907B1928A35DF81D59C0DB6584A03D', '5682F34376BFB038C7AB74C477023A1710517E64B0EA909A85B124E3D306C7CD', '9314676847EA45277A2F651A14323E72AFA67CA6756D8EF8DFDC760BAC2DD9DD', '8365AF4460CED1394991CB5E03DA9CAC833D0DE7F47C62DC55B62827011993BC', '8365AF4460CED1394991CB5E03DA9CAC833D0DE7F47C62DC55B62827011993BC', '6FC8BFB92060DA1C7C96BB78B6E48AA3086E23D53D1ECAA0D061C7883E4A298C')
    'scripts/check-panels.mjs' = @('7AD8FAC65C479F9295854EB81F2F78CAFF302D78997367591F7B245A0E0AE75B', '7AD8FAC65C479F9295854EB81F2F78CAFF302D78997367591F7B245A0E0AE75B', '39ABFD090965FE79E594F61174F4F248F2BB5A74FC6BC4D8C317D1F0A74CD247', '5E2BFCDEEB3C240FABA5E0392FAAB535FCEF63CC594486D1F93D33C89C834A5D', 'D71968FCAEC4F0D974B023DFCDA0FE5725B00F6E1144DAFA7B77EDF128380239', 'D71968FCAEC4F0D974B023DFCDA0FE5725B00F6E1144DAFA7B77EDF128380239')
    'scripts/deck.py' = @('261E5E71B7926DA0C8B0CA3DAE2C8434260E29DAA1CDFD20DC061C1E8DD052AB', '93D425143E577C4D152A8531B533A8C3DE808C8DE79C13173F8058A3DE0CFB63', '4A1BDF0829CF841FCC000AAFF7EB90D2E09EBCC02D8D1EF2C727DCEE3DC5F4C3', 'E186F9F95C14765A8CFAF82D09366F905DC45F744D520EE795808D6B8E15FF12', 'E186F9F95C14765A8CFAF82D09366F905DC45F744D520EE795808D6B8E15FF12', 'E186F9F95C14765A8CFAF82D09366F905DC45F744D520EE795808D6B8E15FF12')
    'scripts/journal.py' = @('172300DAD76A13B7E8CC567B01D378B96E6E2CCD3B8F42D64E08ED630A3FADAA', 'FB21224B8D237110282AC19F9C32DD0EDFD5E9644DE9D38A0F4CC5475F72B1CA', 'E21A4427FF2663CBBE1FB6C7014E347459D3EBA5EC5F80892FFFF27CE70601F5', '2FD5D01896CDE0860B1CD8460A44C9316CF06155D1CA18B2A16BD98F82F01DA1', '2FD5D01896CDE0860B1CD8460A44C9316CF06155D1CA18B2A16BD98F82F01DA1', 'E85CA937850359BC6234DB9C81592DAEC2ABD4EC888F414FD930AE77AAA1D66E')
    'scripts/paper.py' = @('00495BC925B38A587D4DD5B1415EF421910EF69C3041E445FC7505AC90A670DD', '00495BC925B38A587D4DD5B1415EF421910EF69C3041E445FC7505AC90A670DD', '00495BC925B38A587D4DD5B1415EF421910EF69C3041E445FC7505AC90A670DD', '00495BC925B38A587D4DD5B1415EF421910EF69C3041E445FC7505AC90A670DD', '00495BC925B38A587D4DD5B1415EF421910EF69C3041E445FC7505AC90A670DD', '00495BC925B38A587D4DD5B1415EF421910EF69C3041E445FC7505AC90A670DD')
    'scripts/preview.py' = @('F212EA1E7EA53C4D0EDE5604C0EB774A68EE3C2C0C8D85DA12E2D7DE8671E0D2', 'F212EA1E7EA53C4D0EDE5604C0EB774A68EE3C2C0C8D85DA12E2D7DE8671E0D2', 'F212EA1E7EA53C4D0EDE5604C0EB774A68EE3C2C0C8D85DA12E2D7DE8671E0D2', 'F212EA1E7EA53C4D0EDE5604C0EB774A68EE3C2C0C8D85DA12E2D7DE8671E0D2', 'F212EA1E7EA53C4D0EDE5604C0EB774A68EE3C2C0C8D85DA12E2D7DE8671E0D2', 'F212EA1E7EA53C4D0EDE5604C0EB774A68EE3C2C0C8D85DA12E2D7DE8671E0D2')
    'scripts/render.mjs' = @('C1E6DC78065865D425E9FEE0DB5054B171A8AF4302A07222706D4B2E810DE071', 'C1E6DC78065865D425E9FEE0DB5054B171A8AF4302A07222706D4B2E810DE071', 'C1E6DC78065865D425E9FEE0DB5054B171A8AF4302A07222706D4B2E810DE071', 'C1E6DC78065865D425E9FEE0DB5054B171A8AF4302A07222706D4B2E810DE071', 'C1E6DC78065865D425E9FEE0DB5054B171A8AF4302A07222706D4B2E810DE071', 'C1E6DC78065865D425E9FEE0DB5054B171A8AF4302A07222706D4B2E810DE071')
    'SKILL.md' = @('88B0C72770ED9DBB57D07BAA57A5EA0BE9300BEE1661EB80EA29AF9E78FDE2F7', '5FE3E3BE419998430212A6A4440C061D87EB0265135F476CA85DF173619AF3E6', 'BF644EBC68590161E5E6EB82C9FE98AF8507ACB32587646EB85D6865AC87682C', '34B7AE4931A14A0A98076B0B5D6638AB149565B973088714CA220925B230357E', '44FED7BEFF7329DE88705A43AE52EE34E00EECE6715C679E177552DB313EAD70', 'D0A1CD6988BAB0AA330015E1A68F157B29E04160E222BE710B496971BC13E3A9')
}
$dirs = @('agents','references','scripts')

function Get-ByteHash([byte[]]$bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','') }
    finally { $sha.Dispose() }
}

# Reject links even when they occur in an ancestor or point to a missing target.
function Test-LocalPath([string]$path, [bool]$directory) {
    if ($path -notmatch '^[a-z]:\\' -or [IO.Path]::GetFullPath($path) -ne $path) {
        throw "Expected an absolute local path at $path"
    }
    if ([IO.DriveInfo]::new($path.Substring(0,3)).DriveType -notin 'Fixed','Removable') {
        throw "Expected a local drive at $path"
    }
    $parent = [IO.Path]::GetDirectoryName($path)
    if ($parent -and !(Test-LocalPath $parent $true)) { return $false }
    try { $attributes = [IO.File]::GetAttributes($path) }
    catch [IO.FileNotFoundException] { return $false }
    catch [IO.DirectoryNotFoundException] { return $false }
    if ($attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Linked path at $path" }
    if ([bool]($attributes -band [IO.FileAttributes]::Directory) -ne $directory) {
        throw "Unexpected path type at $path"
    }
    if (!$directory -and (Get-Item -LiteralPath $path -Force).LinkType) { throw "Linked file at $path" }
    return $true
}

# The profile's own .agents may be a single local NTFS junction. Resolve it
# once, operate on the physical path and recheck the mapping before writes.
function Resolve-RjcAgents {
    if (!(Test-LocalPath $HOME $true)) { throw 'User profile not found.' }
    $aliasPath = Join-Path $HOME '.agents'
    try { $attributes = [IO.File]::GetAttributes($aliasPath) }
    catch [IO.FileNotFoundException] { return $aliasPath }
    catch [IO.DirectoryNotFoundException] { return $aliasPath }
    if (!($attributes -band [IO.FileAttributes]::Directory)) { throw "Expected directory at $aliasPath" }
    if (!($attributes -band [IO.FileAttributes]::ReparsePoint)) { return $aliasPath }
    $link = Get-Item -LiteralPath $aliasPath -Force
    if ($link.LinkType -cne 'Junction' -or @($link.Target).Count -ne 1) {
        throw "Unsupported profile link at $aliasPath"
    }
    $target = [string]@($link.Target)[0]
    if ($target -notmatch '^[a-z]:\\' -or [IO.Path]::GetFileName($target) -cne '.agents' -or
        $target -eq $aliasPath -or !(Test-LocalPath $target $true)) {
        throw 'Expected a single junction to an existing local .agents directory.'
    }
    return $target
}

function Assert-RjcMapping {
    if ((Resolve-RjcAgents) -cne $agents) { throw 'Profile directory mapping changed. Stopping.' }
}

function Get-ValidatedPayload([string]$path) {
    if (!(Test-LocalPath $path $false)) { throw 'Keep the original ZIP beside this installer.' }
    $bytes = [IO.File]::ReadAllBytes($path)
    if ((Get-ByteHash $bytes) -cne $expectedZip) { throw 'ZIP checksum failed. Use the matching ZIP and installer.' }
    Add-Type -AssemblyName System.IO.Compression
    $data = @{}
    $buffer = [IO.MemoryStream]::new($bytes, $false)
    try {
        $zip = [IO.Compression.ZipArchive]::new($buffer, [IO.Compression.ZipArchiveMode]::Read)
        try {
            if ($zip.Entries.Count -ne 12) { throw 'Unexpected ZIP entry count.' }
            foreach ($relative in $files.Keys) {
                $entry = $zip.GetEntry("$name/$relative")
                if (!$entry -or $entry.FullName -cne "$name/$relative") { throw "Missing entry $relative" }
                $stream = $entry.Open()
                $out = [IO.MemoryStream]::new()
                try { $stream.CopyTo($out); $data[$relative] = $out.ToArray() }
                finally { $stream.Dispose(); $out.Dispose() }
                if ((Get-ByteHash $data[$relative]) -cne $files[$relative][5]) {
                    throw "ZIP content mismatch at $relative"
                }
            }
        } finally { $zip.Dispose() }
    } finally { $buffer.Dispose() }
    return $data
}

# Enumerate only known directories. Include hidden files and empty directories.
function Get-RjcVersion([string]$folder) {
    if (!(Test-LocalPath $folder $true)) { return 'absent' }
    $matchesV4 = $true
    $matchesV5 = $true
    $matchesV6 = $true
    $matchesV7 = $true
    $matchesV8 = $true
    $matchesV81 = $true
    foreach ($sub in @('') + $dirs) {
        $current = $folder
        $prefix = ''
        if ($sub) { $current = Join-Path $folder $sub; $prefix = "$sub/" }
        if (!(Test-LocalPath $current $true)) { throw "Missing directory $current" }
        foreach ($item in [IO.DirectoryInfo]::new($current).GetFileSystemInfos()) {
            if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Linked entry at $($item.FullName)" }
            $relative = $prefix + $item.Name
            if ($item.Attributes -band [IO.FileAttributes]::Directory) {
                if ($relative -cnotin $dirs) { throw "Unknown directory at $($item.FullName)" }
            } elseif ($relative -cnotin $files.Keys) {
                throw "Unknown file at $($item.FullName)"
            }
        }
    }
    foreach ($relative in $files.Keys) {
        $path = Join-Path $folder $relative
        if (!(Test-LocalPath $path $false)) { throw "Missing file $path" }
        $hash = Get-ByteHash ([IO.File]::ReadAllBytes($path))
        if ($hash -cne $files[$relative][0]) { $matchesV4 = $false }
        if ($hash -cne $files[$relative][1]) { $matchesV5 = $false }
        if ($hash -cne $files[$relative][2]) { $matchesV6 = $false }
        if ($hash -cne $files[$relative][3]) { $matchesV7 = $false }
        if ($hash -cne $files[$relative][4]) { $matchesV8 = $false }
        if ($hash -cne $files[$relative][5]) { $matchesV81 = $false }
        if (!$matchesV4 -and !$matchesV5 -and !$matchesV6 -and !$matchesV7 -and !$matchesV8 -and !$matchesV81) { throw "Modified or mixed installation at $folder. No overwrite allowed." }
    }
    if ($matchesV81) { return 'v8.1' }
    if ($matchesV8) { return 'v8' }
    if ($matchesV7) { return 'v7' }
    if ($matchesV6) { return 'v6' }
    if ($matchesV5) { return 'v5' }
    if ($matchesV4) { return 'v4' }
    throw "Unrecognized installation at $folder"
}

function Assert-NoDuplicate {
    if (!(Test-LocalPath $skills $true)) { return }
    foreach ($item in [IO.DirectoryInfo]::new($skills).GetFileSystemInfos()) {
        if ($item.Name -ceq $name) { continue }
        if ($item.Name -eq $name) { throw "Skill name differs only in case at $($item.FullName)" }
        if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Linked entry at $($item.FullName)" }
        if (!($item.Attributes -band [IO.FileAttributes]::Directory)) { continue }
        $md = Join-Path $item.FullName 'SKILL.md'
        if ((Test-LocalPath $md $false) -and ((Get-Content -LiteralPath $md -TotalCount 12 -Encoding UTF8) -match '^\s*name:\s*[\x22\x27]?research-journal-club[\x22\x27]?\s*$')) {
            throw "Skill name already in use at $($item.FullName)"
        }
    }
}

# Atomic, same-volume directory renames only. Never merge into a destination.
function Move-RjcFolder([string]$from, [string]$to, [string]$version) {
    $allowed = (($from -ceq $destination -and $to -ceq $backup) -or
                ($from -ceq $stage -and $to -ceq $destination) -or
                ($from -ceq $backup -and $to -ceq $destination))
    if (!$allowed) { throw 'Unexpected move request.' }
    foreach ($path in @($from, $to)) {
        $boundary = $agents
        if ($path -ceq $destination) { $boundary = $skills }
        if ([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($path)) -cne $boundary -or
            !(Test-LocalPath $boundary $true)) { throw "Unexpected directory boundary at $path" }
    }
    if ((Get-RjcVersion $from) -ne $version -or (Test-LocalPath $to $true)) {
        throw 'Directory changed during installation.'
    }
    Assert-RjcMapping
    [IO.Directory]::Move($from, $to)
}

try {
    if (!(Test-LocalPath $env:RJC_INSTALLER $false)) { throw 'Installer path missing.' }
    $zipPath = Join-Path ([IO.Path]::GetDirectoryName($env:RJC_INSTALLER)) "$name.zip"
    $data = Get-ValidatedPayload $zipPath
    Write-Host '[OK] ZIP and all 12 packaged files verified.'
    $agents = Resolve-RjcAgents
    $skills = Join-Path $agents 'skills'
    $destination = Join-Path $skills $name
    Write-Host 'Destination' $destination
    Assert-NoDuplicate
    $version = Get-RjcVersion $destination
    Assert-RjcMapping
    if ($version -eq 'v8.1') { Write-Host '[OK] v8.1 already installed. All 12 files verified.'; exit 0 }
    $upgrade = $version -in 'v4','v5','v6','v7','v8'
    if ($upgrade) { Write-Host "[OK] Exact $version found. Upgrade will retain a backup outside skills." }
    else { Write-Host '[OK] Ready for a new installation.' }
    if ($env:RJC_MODE -eq 'check') { Write-Host '[OK] Preflight passed. No changes made.'; exit 0 }
    if ($env:RJC_MODE -notin 'install','quiet') { throw 'Unknown mode.' }

    foreach ($dir in @($agents,$skills)) {
        Assert-RjcMapping
        if (!(Test-LocalPath $dir $true)) { [void][IO.Directory]::CreateDirectory($dir) }
        if (!(Test-LocalPath $dir $true)) { throw "Could not create $dir" }
    }
    $id = [guid]::NewGuid().ToString('N')
    $stage = Join-Path $agents "rjc-stage-$id"
    $backup = Join-Path $agents "$name-$version-$id"
    if ((Test-LocalPath $stage $true) -or (Test-LocalPath $backup $true)) { throw 'Staging paths are in use.' }
    Assert-RjcMapping
    [void](New-Item -ItemType Directory -Path $stage)
    foreach ($sub in $dirs) {
        Assert-RjcMapping
        if (!(Test-LocalPath $stage $true)) { throw 'Staging area changed.' }
        [void](New-Item -ItemType Directory -Path (Join-Path $stage $sub))
    }
    foreach ($relative in $files.Keys) {
        $path = Join-Path $stage $relative
        Assert-RjcMapping
        if (Test-LocalPath $path $false) { throw "Unexpected staging file $path" }
        $stream = [IO.File]::Open($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $stream.Write($data[$relative], 0, $data[$relative].Length) } finally { $stream.Dispose() }
    }
    if ((Get-RjcVersion $stage) -ne 'v8.1') { throw 'Staging verification failed.' }
    Assert-NoDuplicate
    $moved = $false
    try {
        if ($upgrade) {
            Move-RjcFolder $destination $backup $version
            $moved = $true
            Write-Host "Original $version backup" $backup
            if ((Get-RjcVersion $backup) -ne $version) { throw 'Backup verification failed.' }
        }
        Move-RjcFolder $stage $destination 'v8.1'
    } catch {
        $problem = $_.Exception.Message
        if ($moved) {
            try {
                Move-RjcFolder $backup $destination $version
                Write-Host "[OK] Restored $version."
            } catch { throw "$problem Restore stopped. Check the original backup at $backup. $($_.Exception.Message)" }
        }
        throw $problem
    }
    if ((Get-RjcVersion $destination) -ne 'v8.1') { throw 'Final verification failed.' }
    Assert-RjcMapping
    Write-Host '[OK] Installed v8.1. All 12 files verified.'
    exit 0
} catch {
    Write-Host ('[STOP] ' + $_.Exception.Message)
    exit 1
}
