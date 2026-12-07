# Plain PowerShell tests for the pure helpers in rust.ps1 (no Pester: Windows ships
# Pester 3.4, whose syntax Pester 5 rejects). Run:
#   powershell -NoProfile -File tests\rust.Tests.ps1
#   pwsh -NoProfile -File tests\rust.Tests.ps1
# Exit code 0 = all passed.

$env:RD_DEPLOY_NO_RUN = '1'
. (Join-Path $PSScriptRoot '..\rust.ps1')
Remove-Item Env:\RD_DEPLOY_NO_RUN
# Stop, not Continue: an error inside a Check argument would skip that check and still
# end with "All passed".
$ErrorActionPreference = 'Stop'

$script:failed = 0
function Check([string]$name, [bool]$ok) {
    if ($ok) { Write-Host "PASS  $name" -ForegroundColor Green }
    else { Write-Host "FAIL  $name" -ForegroundColor Red; $script:failed++ }
}

$top = @{ 'rendezvous_server' = 'rd.example.org:21116' }
$opt = @{
    'custom-rendezvous-server' = 'rd.example.org'
    'key'                      = 'AbC+/9xyz='
    'direct-server'            = 'Y'
    'direct-access-port'       = '21118'
}

# A file RustDesk 1.5.x wrote, with settings the deploy must not touch.
$existing = @"
rendezvous_server = 'old.example.org:21116'
nat_type = 1
serial = 0
unlock_pin = 'pin-enc'
trusted_devices = 'dev-enc'

[options]
2fa = 'totp-secret-enc'
approve-mode = 'password'
custom-rendezvous-server = 'old.example.org'
key = 'OLDKEY'
whitelist = '10.0.0.0/8'
"@

$merged = Set-RustDeskToml $existing $top $opt
$parsed = Read-RustDeskToml $merged

Check 'merge sets server and key'          ((Test-RustDeskToml $merged $top $opt))
Check 'merge keeps 2fa'                    ($parsed.options['2fa'] -eq 'totp-secret-enc')
Check 'merge keeps approve-mode'           ($parsed.options['approve-mode'] -eq 'password')
Check 'merge keeps whitelist'              ($parsed.options['whitelist'] -eq '10.0.0.0/8')
Check 'merge keeps trusted devices + pin'  ($parsed.top['trusted_devices'] -eq 'dev-enc' -and $parsed.top['unlock_pin'] -eq 'pin-enc')
Check 'merge does not duplicate keys'      (([regex]::Matches($merged, "(?m)^key = ")).Count -eq 1)
Check 'merge keeps server line in top'     ($parsed.top['rendezvous_server'] -eq 'rd.example.org:21116' -and -not $parsed.options.ContainsKey('rendezvous_server'))
Check 'merge is idempotent'                ((Set-RustDeskToml $merged $top $opt) -eq $merged)

$fresh = Set-RustDeskToml '' $top $opt
Check 'empty file gets all keys'           ((Test-RustDeskToml $fresh $top $opt))
Check 'empty file gets [options] section'  ($fresh -match '(?m)^\[options\]$')

$noOptions = Set-RustDeskToml "rendezvous_server = 'x:21116'`r`nnat_type = 1`r`n" $top $opt
Check 'file without [options] (CRLF)'      ((Test-RustDeskToml $noOptions $top $opt) -and (Read-RustDeskToml $noOptions).top['nat_type'] -eq '1')

$otherSection = Set-RustDeskToml "[options]`nkey = 'OLD'`n[other]`nkey = 'keep'`n" $top $opt
Check 'key in another section untouched'   ($otherSection -match "(?m)^\[other\]\nkey = 'keep'")

Check 'test fails on wrong key'            (-not (Test-RustDeskToml $existing $top $opt))
Check 'test reads double-quoted values'    ((Read-RustDeskToml "[options]`nkey = `"Q`"").options['key'] -eq 'Q')

$threw = $false
try { Set-RustDeskToml '' $top @{ key = "bad'quote" } | Out-Null } catch { $threw = $true }
Check 'quote in value is rejected'         $threw

Check 'version 1.5.0+68'                   ((ConvertTo-RustDeskVersion '1.5.0+68') -eq [version]'1.5.0')
Check 'version v1.5.1'                     ((ConvertTo-RustDeskVersion 'v1.5.1') -eq [version]'1.5.1')
Check 'version garbage is null'            ($null -eq (ConvertTo-RustDeskVersion 'nightly'))
Check 'old build is lower'                 ((ConvertTo-RustDeskVersion '1.5.0+68') -lt (ConvertTo-RustDeskVersion '1.5.1'))

# ---- Editions ----
Check 'edition: TEBIN exe'                 ((Get-RustDeskEdition 'TEBIN Remote (RustDesk)') -eq 'tebin')
Check 'edition: official exe'              ((Get-RustDeskEdition 'RustDesk Remote Desktop') -eq 'official')
Check 'edition: nothing installed'         ($null -eq (Get-RustDeskEdition ''))

Check 'build from ProductVersion'          ((ConvertTo-RustDeskBuild '1.5.4+12') -eq 12)
Check 'build from tag'                     ((ConvertTo-RustDeskBuild '1.5.4-tebin.2') -eq 2)
Check 'no build number is 0'               ((ConvertTo-RustDeskBuild '1.5.4') -eq 0)

$T = 'tebin'; $O = 'official'
Check 'install: nothing installed'         ((Test-InstallNeeded ''  ''         $T '1.5.4-tebin.1') -eq $true)
Check 'install: same TEBIN build'          ((Test-InstallNeeded $T  '1.5.4+1'  $T '1.5.4-tebin.1') -eq $false)
Check 'install: newer TEBIN build'         ((Test-InstallNeeded $T  '1.5.4+1'  $T '1.5.4-tebin.2') -eq $true)
Check 'install: build 10 is above 9'       ((Test-InstallNeeded $T  '1.5.4+9'  $T '1.5.4-tebin.10') -eq $true)
Check 'install: newer TEBIN is kept'       ((Test-InstallNeeded $T  '1.5.5+1'  $T '1.5.4-tebin.2') -eq $false)
Check 'install: official to older TEBIN'   ((Test-InstallNeeded $O  '1.5.5+73' $T '1.5.4-tebin.1') -eq $true)
Check 'install: TEBIN to official'         ((Test-InstallNeeded $T  '1.5.4+1'  $O '1.5.4') -eq $true)
Check 'install: same official'             ((Test-InstallNeeded $O  '1.5.4+72' $O '1.5.4') -eq $false)
Check 'install: newer official'            ((Test-InstallNeeded $O  '1.5.3+71' $O '1.5.4') -eq $true)
Check 'install: unreadable version'        ((Test-InstallNeeded $O  ''         $O '1.5.4') -eq $true)

Check 'choice 1'                           ((Resolve-EditionChoice '1' $O) -eq $T)
Check 'choice 2'                           ((Resolve-EditionChoice '2' $T) -eq $O)
Check 'choice with spaces'                 ((Resolve-EditionChoice ' 1 ' $O) -eq $T)
Check 'Enter keeps official'               ((Resolve-EditionChoice '' $O) -eq $O)
Check 'Enter keeps TEBIN'                  ((Resolve-EditionChoice '' $T) -eq $T)
Check 'Enter on a new PC is TEBIN'         ((Resolve-EditionChoice '' '') -eq $T)
Check 'choice 3 asks again'                ($null -eq (Resolve-EditionChoice '3' $O))
Check 'typo asks again'                    ($null -eq (Resolve-EditionChoice 'tebn' $O))

function New-Asset([string]$name) { [pscustomobject]@{ name = $name; browser_download_url = "https://example.org/$name" } }
$tebinRelease = [pscustomobject]@{ assets = @((New-Asset 'SHA256SUMS.txt'), (New-Asset 'rustdesk-tebin-1.5.4-tebin.1-x86_64.exe')) }
$officialRelease = [pscustomobject]@{ assets = @(
    (New-Asset 'rustdesk-1.5.4-aarch64.exe'), (New-Asset 'rustdesk-1.5.4-x86_64.msi'),
    (New-Asset 'rustdesk-1.5.4-x86-sciter.exe'), (New-Asset 'rustdesk-1.5.4-x86_64.exe')) }
Check 'asset: TEBIN'                       ((Select-ReleaseAsset $tebinRelease $T) -eq 'https://example.org/rustdesk-tebin-1.5.4-tebin.1-x86_64.exe')
Check 'asset: official x86_64 exe'         ((Select-ReleaseAsset $officialRelease $O) -eq 'https://example.org/rustdesk-1.5.4-x86_64.exe')
Check 'asset: no TEBIN exe is null'        ($null -eq (Select-ReleaseAsset $officialRelease $T))
Check 'asset: empty release is null'       ($null -eq (Select-ReleaseAsset ([pscustomobject]@{ assets = @() }) $T))

$msi   = [pscustomobject]@{ DisplayName = 'RustDesk'; WindowsInstaller = 1 }
$exe   = [pscustomobject]@{ DisplayName = 'RustDesk' }
$other = [pscustomobject]@{ DisplayName = 'Other'; WindowsInstaller = 1 }
Check 'msi: RustDesk MSI found'            ((Test-RustDeskMsi @($other, $msi)) -eq $true)
Check 'msi: RustDesk exe install'          ((Test-RustDeskMsi @($other, $exe)) -eq $false)
Check 'msi: nothing installed'             ((Test-RustDeskMsi @()) -eq $false)

Check 'password: Enter keeps'              ((Get-PasswordVerdict '' '' $true) -eq 'keep')
Check 'password: Enter on a new PC'        ((Get-PasswordVerdict '' '' $false) -eq 'short')
Check 'password: too short'                ((Get-PasswordVerdict 'seven77' 'seven77' $true) -eq 'short')
Check 'password: ok'                       ((Get-PasswordVerdict 'longenough' 'longenough' $true) -eq 'ok')
Check 'password: case differs'             ((Get-PasswordVerdict 'longenough' 'Longenough' $true) -eq 'mismatch')
Check 'password: double quote'             ((Get-PasswordVerdict 'long"enough' 'long"enough' $true) -eq 'quote')

# ---- Deploy flow up to the install, with everything outside the script stubbed ----
# Functions win over cmdlets, so nothing here reaches the network, the service or an
# installer. Every step after the download throws: a case that gets there has failed.
$workDir = Join-Path ([IO.Path]::GetTempPath()) 'RustDeskDeployTests'
$logFile = Join-Path $workDir 'test.log'
$installTemp = Join-Path $workDir 'setup.exe'
function Test-Admin { $true }
function Clear-Host { }
function Show { param([string]$msg, [string]$color) $script:shown += "$msg`n" }
function Read-Host { param($Prompt, [switch]$AsSecureString)
    if ($AsSecureString) {
        if ($Prompt -match 'token') { return New-Object Security.SecureString }
        $script:passwordPrompts += $Prompt
        if (-not $script:secrets.Count) { throw 'asked for a password once too often' }
        $text, $script:secrets = $script:secrets
        $script:secrets = @($script:secrets | Where-Object { $null -ne $_ })
        $secure = New-Object Security.SecureString
        foreach ($c in "$text".ToCharArray()) { $secure.AppendChar($c) }
        return $secure
    }
    $answer, $script:answers = $script:answers
    return $answer
}
function Invoke-RestMethod { param($Uri, $Headers, [switch]$UseBasicParsing)
    $script:urls += $Uri
    if ($Uri -match 'rd\.tebin\.pro') { return [pscustomobject]@{ server = 'rd.example.org'; key = 'K' } }
    if (-not $script:apiRelease) { throw 'API down' }
    return $script:apiRelease
}
function Invoke-WebRequest { param($Uri, $OutFile, [switch]$UseBasicParsing) $script:urls += $Uri; throw 'download failed' }
function Get-ItemProperty { return $script:uninstall }
function Get-InstalledRustDesk { return $script:present }
function Invoke-RD { param([string[]]$Arguments)
    $script:rdCalls += ($Arguments -join ' ')
    if ($Arguments[0] -eq '--password') { return 'Done!' }
    return '123456789'
}
function Start-Process { throw 'must not start an installer' }
function Start-RD { throw 'must not touch the service' }
function Stop-RD { throw 'must not touch the service' }

# The service's files live in the test folder; $svcPassword holds the permanent password.
$svcConfig = Join-Path $workDir 'svc\RustDesk2.toml'
$svcPassword = Join-Path $workDir 'svc\RustDesk.toml'
New-Item -ItemType Directory (Split-Path $svcConfig) -Force | Out-Null
function Set-StoredPassword([string]$Value) { [IO.File]::WriteAllText($svcPassword, "enc_id = 'x'`npassword = '$Value'`nsalt = 's'`n") }

function Invoke-Case($Answers, $Present, $Release, $Uninstall, $Secrets = @(''), $Stored = '00stored') {
    $script:answers = @($Answers); $script:present = $Present; $script:apiRelease = $Release
    $script:uninstall = $Uninstall; $script:urls = @(); $script:shown = ''
    $script:secrets = @($Secrets); $script:passwordPrompts = @(); $script:rdCalls = @()
    Set-StoredPassword $Stored
    Invoke-Deploy
}
$official153 = @{ Edition = 'official'; Version = '1.5.3+71' }
$tebinFull = [pscustomobject]@{ tag_name = '1.5.4-tebin.1'; assets = $tebinRelease.assets }
$tebinBare = [pscustomobject]@{ tag_name = '1.5.4-tebin.1'; assets = @() }

Invoke-Case '1' $official153 $tebinFull @($exe)
Check 'flow: TEBIN comes from the fork'    ($urls -contains 'https://example.org/rustdesk-tebin-1.5.4-tebin.1-x86_64.exe')
Check 'flow: failed download stops'        ($shown -match 'Could not download the TEBIN installer')
Check 'flow: no official URL for TEBIN'    (-not ($urls -match 'rustdesk/rustdesk/'))

Invoke-Case '1' $official153 $null @($exe)
Check 'flow: API down uses TEBIN fallback' ($urls[-1] -eq $editions.tebin.FallbackUrl -and -not ($urls -match 'rustdesk/rustdesk/'))

Invoke-Case '1' $official153 $tebinBare @($exe)
Check 'flow: missing asset stops'          ($shown -match 'has no Windows x64 installer' -and $urls.Count -eq 2)

Invoke-Case '1' $official153 $tebinFull @($msi)
Check 'flow: MSI stops before download'    ($shown -match 'MSI package' -and $urls.Count -eq 2)

Invoke-Case @('x', '2') $official153 $null @($exe)
Check 'flow: typo asks again'              ($shown -match 'Type 1 or 2' -and $urls[-1] -eq $editions.official.FallbackUrl)

# No permanent password on the PC: there is nothing to keep, so Enter asks again.
Invoke-Case '1' $official153 $tebinFull @($exe) @('', '', 'longenough', 'longenough') ''
Check 'flow: no password, keep not offered' (-not ($passwordPrompts -match 'keep the current'))
Check 'flow: no password, Enter asks again' ($shown -match 'Too short' -and $secrets.Count -eq 0)

# ---- The part after the install, on an up-to-date PC ----
# It writes config files: every target must be inside the test folder. Get-CimInstance is
# stubbed so that the logged-on user's real profile is never found.
$realAppData = $env:APPDATA
$env:APPDATA = Join-Path $workDir 'appdata'
function Get-CimInstance { return $null }
function Start-Sleep { }
function Stop-RD { }
function Start-RD { if ($null -ne $script:passwordAfter) { Set-StoredPassword $script:passwordAfter }; return $true }
$tebin154 = @{ Edition = 'tebin'; Version = '1.5.4+1' }
try {
    $passwordAfter = $null
    Invoke-Case '1' $tebin154 $tebinFull @($exe)
    Check 'flow: unchanged password is kept'   ($shown -match 'Password: kept' -and $shown -match 'Deployment complete' -and -not ($rdCalls -match '--password'))

    $passwordAfter = ''
    Invoke-Case '1' $tebin154 $tebinFull @($exe) @('', 'longenough', 'longenough')
    Check 'flow: lost password is asked for'   ($rdCalls -contains '--password "longenough"' -and $shown -match 'Password: OK')

    $passwordAfter = '00other'
    Invoke-Case '1' $tebin154 $tebinFull @($exe) @('', 'longenough', 'longenough')
    Check 'flow: replaced password is asked for' ($rdCalls -contains '--password "longenough"' -and $shown -match 'Password: OK')
} finally {
    $env:APPDATA = $realAppData
}

Remove-Item $workDir -Recurse -Force

if ($script:failed) { Write-Host "$script:failed failed" -ForegroundColor Red; exit 1 }
Write-Host "All passed" -ForegroundColor Green
