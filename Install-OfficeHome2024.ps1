<#
.SYNOPSIS
    Installs Microsoft Office Home 2024 (64-bit, English) on Windows 11 Home and Pro
    with Microsoft's own Office Deployment Tool.

.DESCRIPTION
    What the script does, in this order:
      1. Checks this PC and helps to fix whatever would make the installation fail.
      2. Gets Microsoft's setup.exe and checks Microsoft's signature on it.
      3. Saves all Office files on this PC (about 3.6 GB) and checks every file.
      4. Removes older Office versions, but only after you said yes.
      5. Installs Office from the saved files.
      6. Checks that Word, Excel and PowerPoint are really there.

    It is safe to run it again at any time. Files that are complete are not downloaded again.
    It does not activate Office. Do that afterwards with your own license.

.PARAMETER Folder
    Where to keep the Office files. Not needed normally: the script uses its own folder when the
    Office files are next to it (USB drive), and C:\OfficeHome2024 otherwise. When C:\OfficeHome2024
    already has a complete set, that set is used and nothing is downloaded again.

.PARAMETER DownloadOnly
    Only save and check the files (for a USB drive). Nothing is installed or removed.

.PARAMETER CheckOnly
    Only check this PC and show the result. Nothing is changed, downloaded or installed.

.PARAMETER Hop
    Used by the script itself when it restarts itself as administrator. Do not set it.
#>
[CmdletBinding()]
param(
    [string]$Folder = '',
    [switch]$DownloadOnly,
    [switch]$CheckOnly,
    [int]$Hop = 0
)

# Smart App Control and similar Windows policies run unknown scripts in a restricted mode. This
# script cannot work in that mode, so it says so in plain words. (Only simple commands work here.)
if ("$($ExecutionContext.SessionState.LanguageMode)" -ne 'FullLanguage') {
    Write-Host ''
    Write-Host '[STOP] Windows only lets this script run in a restricted mode, so it cannot install Office.' -ForegroundColor Red
    Write-Host '       Nothing was changed on this PC. The usual reason is "Smart App Control".'
    Write-Host ''
    Write-Host 'What to do - choose ONE:'
    Write-Host '  A. Keep your security settings and use Microsoft''s offline installer instead (5.5 GB):'
    Write-Host '     1. Download https://officecdn.microsoft.com/db/492350F6-3A01-4F97-B9C0-C7C6DDF67D60/media/en-us/Home2024Retail.img'
    Write-Host '     2. Double-click the downloaded file, open the folder "Office", double-click "Setup64.exe".'
    Write-Host '  B. Turn the feature off: Windows Security > App & browser control > Smart App Control settings > Off.'
    Write-Host '     Then run this script again. Check there afterwards whether Windows offers to turn it back on.'
    Write-Host '     If it is already off, this PC is managed by a company or school: ask its IT department.'
    Write-Host ''
    Write-Host 'Error ID: SCRIPT-RESTRICTED'
    if ($MyInvocation.InvocationName -ne '.') {
        $null = Read-Host 'Press Enter to close'
        exit 1
    }
}

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

# ==================================================================================================
#  Settings
# ==================================================================================================
$script:Release    = '2026-12-23d'     # version of this script, noted in the log
$script:Title      = 'Office Home 2024'
$script:Product    = 'Home2024Retail'
$script:Cdn        = 'officecdn.microsoft.com/pr/492350f6-3a01-4f97-b9c0-c7c6ddf67d60'   # "Current" channel
$script:ListUrl    = 'https://config.office.com/api/filelist?Channel=Monthly&Arch=x64&version={0}&lid=en-us&lid=x-none&'
$script:OdtPage    = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'
$script:OdtDirect  = 'https://officecdn.microsoft.com/pr/wsus/setup.exe'
$script:ImageUrl   = 'https://officecdn.microsoft.com/db/492350F6-3A01-4F97-B9C0-C7C6DDF67D60/media/en-us/Home2024Retail.img'
$script:ScriptName = 'Install-OfficeHome2024.ps1'
$script:StartName  = 'START HERE - Install Office.cmd'
$script:FullMB     = 3566      # size of the complete download (1 MB = 1,000,000 bytes)
$script:InstallGB  = 6         # free space that the installation itself needs (Microsoft asks for 4)
$script:Apps       = [ordered]@{ 'Word' = 'WINWORD.EXE'; 'Excel' = 'EXCEL.EXE'; 'PowerPoint' = 'POWERPNT.EXE' }
$script:C2R        = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun'
$script:Sys32      = "$env:SystemRoot\System32"
$script:Ecs        = 'HKCU:\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs'    # where Office keeps the answers of Microsoft's settings server

# Values that change while the script runs
$script:Log     = ''           # log file
$script:LogBad  = $false
$script:Base    = ''           # folder on this PC for logs and working files
$script:Work    = ''
$script:Source  = ''           # folder with the Office files (this PC or a USB drive)
$script:Net     = $null        # result of the internet test
$script:Hashes  = @{}          # checksums already calculated in this run
$script:Fetched = @{}          # how often a file was downloaded completely in this run
$script:Live    = $false       # a progress line is on the screen
$script:Clock   = [Diagnostics.Stopwatch]::StartNew()      # see Get-Minutes
$script:MouseMode = $null      # how the window reacted to the mouse before
$script:Exit    = 1            # 0 = done, 1 = stopped, 2 = cancelled by you, 3 = restart needed
$script:Awake   = $false
$script:NoGo    = @('RU', 'BY')   # countries where Microsoft's setup.exe refuses to work; replaced by its own list as soon as it runs
$script:Found   = 0            # problems seen by -CheckOnly
$script:Blank   = 0            # empty answers in a row that came at once (nobody is at the keyboard)
$script:KitOk   = $false       # the folder can be used on another PC
$script:Utf8    = New-Object Text.UTF8Encoding $true
$script:Inv     = [Globalization.CultureInfo]::InvariantCulture

# ==================================================================================================
#  Screen, log and questions
# ==================================================================================================
function Hide-Personal([string]$Text) {
    # The log may be shared, so names of people and of this PC are left out.
    $Text = $Text -replace '(?i)([a-z]:\\+Users\\+)(?!Public)[^\\"''<>|:]+', '$1(you)'
    if ($env:COMPUTERNAME) { $Text = $Text -replace ('(?i)\b' + [regex]::Escape($env:COMPUTERNAME) + '(?=-\d{8}-\d{4})'), 'PC' }
    return ($Text -replace '//[^@/\s]+@', '//(hidden)@')
}

function Add-LogLine([string]$Text) {
    if (-not $script:Log) { return }
    $line = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $script:Inv) + '  ' + (Hide-Personal $Text) + "`r`n"
    for ($i = 1; $i -le 3; $i++) {
        try { [IO.File]::AppendAllText($script:Log, $line, $script:Utf8); return } catch { Start-Sleep -Milliseconds 150 }
    }
    if (-not $script:LogBad) {
        $script:LogBad = $true
        Write-Host '[WARN] The log file cannot be written at the moment. The script continues without it.' -ForegroundColor Yellow
    }
}

function Get-ScreenWidth {
    $w = 0
    try { $w = $Host.UI.RawUI.WindowSize.Width } catch { $w = 0 }
    if ($w -lt 50) { $w = 100 }
    return [Math]::Min($w, 118)
}

function Split-Text([string]$Text, [int]$Width) {
    foreach ($part in ($Text -split "`r?`n")) {
        $line = ''
        foreach ($word in ($part -split ' ')) {
            if ($line -and ($line.Length + 1 + $word.Length) -gt $Width) { $line; $line = $word }
            elseif ($line) { $line += ' ' + $word }
            else { $line = $word }
        }
        $line
    }
}

function Clear-Live {
    if ($script:Live) {
        Write-Host ("`r" + (' ' * ((Get-ScreenWidth) - 1)) + "`r") -NoNewline
        $script:Live = $false
    }
}

function Write-Live([string]$Text) {
    # A progress line that overwrites itself.
    $w = (Get-ScreenWidth) - 1
    if ($Text.Length -gt $w) { $Text = $Text.Substring(0, $w) }
    Write-Host ("`r" + $Text.PadRight($w)) -NoNewline
    $script:Live = $true
}

function Write-Status {
    param([ValidateSet('OK', 'INFO', 'WARN', 'STOP', 'STEP')][string]$Kind, [string]$Text)
    $tag = @{ OK = '[ OK ] '; INFO = '       '; WARN = '[WARN] '; STOP = '[STOP] '; STEP = '' }[$Kind]
    $color = @{ OK = 'Green'; INFO = 'Gray'; WARN = 'Yellow'; STOP = 'Red'; STEP = 'Cyan' }[$Kind]
    Clear-Live
    if ($Kind -eq 'STEP') { Write-Host '' }
    $pre = $tag
    foreach ($line in @(Split-Text $Text ((Get-ScreenWidth) - $tag.Length - 1))) {
        Write-Host ($pre + $line) -ForegroundColor $color
        $pre = ' ' * $tag.Length
    }
    Add-LogLine ($tag + $Text)
}

function Write-Fix([string[]]$Fix) {
    if (-not $Fix) { return }
    Clear-Live
    Write-Host '       What to do:' -ForegroundColor White
    Add-LogLine '       What to do:'
    $n = 0
    foreach ($f in $Fix) {
        $n++
        $pre = "       $n. "
        foreach ($line in @(Split-Text $f ((Get-ScreenWidth) - 11))) { Write-Host ($pre + $line) -ForegroundColor White; $pre = '          ' }
        Add-LogLine "       $n. $f"
    }
}

function Stop-Script {
    # Ends the script safely with an explanation. Start-Main shows it.
    param([string]$Id, [string]$Problem, [string[]]$Fix = @(), [int]$Code = 1)
    $e = New-Object InvalidOperationException $Problem
    $e.Data['Id'] = $Id
    $e.Data['Fix'] = $Fix -join "`n"
    $e.Data['Code'] = $Code
    throw $e
}

function Read-Answer([string]$Question) {
    # Returns the answer in capitals, or $null when no answer is possible (for example no keyboard).
    Clear-Live
    $piped = $false
    try { $piped = [Console]::IsInputRedirected } catch { Write-Verbose 'no console' }
    try { while ([Console]::KeyAvailable) { $null = [Console]::ReadKey($true) } } catch { Write-Verbose 'no console' }
    $clock = [Diagnostics.Stopwatch]::StartNew()
    try { $a = Read-Host "  >> $Question" } catch { Add-LogLine "  question could not be asked: $Question"; return $null }
    $a = "$a".Trim().ToUpperInvariant()
    # Without a keyboard, Windows PowerShell answers every question at once with an empty line.
    if ($a -or (-not $piped -and $clock.ElapsedMilliseconds -gt 25)) { $script:Blank = 0 } else { $script:Blank++ }
    if ($script:Blank -gt 10) { Add-LogLine "  nobody answers (no keyboard): $Question"; return $null }
    Add-LogLine "  >> $Question -> '$a'"
    return $a
}

function Confirm-Yes([string]$Question) {
    # Only a clear yes counts as yes. Enter, no keyboard or five unclear answers count as no.
    if ($CheckOnly) { Add-LogLine "  check only, not asked: $Question"; return $false }
    for ($i = 0; $i -lt 5; $i++) {
        $a = Read-Answer "$Question  Type Y for yes or N for no"
        if ($null -eq $a) { return $false }
        if ($a -match '^Y(ES)?$') { return $true }
        if ($a -match '^(N|NO)$') { return $false }
        Write-Host '       Please type Y or N and press Enter.' -ForegroundColor Yellow
    }
    return $false
}

function Resolve-Problem {
    # Repeats a test until it passes or you stop. The test returns nothing when all is well,
    # otherwise a table with Id, Problem and Fix. Result: $true, or $false for a problem seen by -CheckOnly.
    param([scriptblock]$Test)
    for ($i = 0; $i -lt 30; $i++) {
        $bad = $null
        foreach ($x in @(& $Test)) { if ($x -is [hashtable]) { $bad = $x } }
        if (-not $bad) { return $true }
        Write-Status WARN $bad.Problem
        Write-Fix $bad.Fix
        if ($CheckOnly) { $script:Found++; return $false }
        $a = Read-Answer 'Press Enter when done, to check again. Type S to stop'
        if ($null -eq $a -or $a -match '^S') { break }
    }
    Stop-Script @bad
}

# ==================================================================================================
#  Small helpers
# ==================================================================================================
function Get-Reg([string]$Key, [string]$Name) {
    # One registry value, or nothing when it does not exist.
    try {
        $v = (Get-Item -LiteralPath $Key -ErrorAction Stop).GetValue($Name)
        if ($v -is [array]) { return , $v }
        return $v
    }
    catch { return $null }
}

function Get-RootError($Exception) {
    # PowerShell wraps errors. This finds the original one.
    $e = $Exception
    while ($e.InnerException -and -not ($e -is [Net.WebException])) { $e = $e.InnerException }
    return $e
}

function Get-FreeGB([string]$Path) {
    try { return [Math]::Round((New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($Path))).AvailableFreeSpace / 1GB, 1) }
    catch { return $null }
}

function Get-FolderMB([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return 0 }
    $sum = [long]0
    foreach ($f in @(Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue)) { $sum += $f.Length }
    return [Math]::Round($sum / 1e6)
}

function New-Folder([string]$Path) { $null = [IO.Directory]::CreateDirectory($Path) }

function Remove-Path([string]$Path) {
    # Deletes a file or folder. Returns $true when it is gone.
    for ($i = 1; $i -le 3; $i++) {
        if (-not (Test-Path -LiteralPath $Path)) { return $true }
        try { Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop }
        catch {
            Add-LogLine "  delete failed: $Path : $($_.Exception.Message)"
            if (Test-Path -LiteralPath $Path -PathType Container) { $null = Invoke-Tool "$script:Sys32\cmd.exe" "/c rd /s /q `"$Path`"" 300 }
            Start-Sleep -Seconds 1
        }
    }
    return (-not (Test-Path -LiteralPath $Path))
}

function Invoke-Patiently([string]$LockedFile, [scriptblock]$Action) {
    # Security programs often hold a new file for some seconds. Tries again for about half a minute, then explains.
    for ($attempt = 1; $attempt -le 12; $attempt++) {
        try { & $Action; return }
        catch {
            $err = Get-RootError $_.Exception
            if ($err.HResult -notin -2147024864, -2147024863, -2147024891) { throw }           # only: in use, locked, no access
            Add-LogLine "  $LockedFile is in use (attempt $attempt): $($err.Message)"
            if ($attempt -lt 12) { Start-Sleep -Seconds 3 }
        }
    }
    Stop-Script -Id 'FILE-LOCKED' -Problem "The file $LockedFile is in use by another program, so the script cannot continue." -Fix @(
        'Pause security programs other than Windows Security (Norton, McAfee, Avast, ...).', 'Restart the PC and run this script again. The downloaded files are kept.',
        'If the script then offers to clear away unfinished Office parts, answer Y.')
}

function Invoke-Tool {
    # Runs a small Windows tool and returns its exit code and text. Never throws, never waits forever.
    param([string]$File, [string]$Arguments = '', [int]$TimeoutSec = 60)
    $r = New-Object psobject -Property @{ Code = -1; Text = ''; TimedOut = $false }
    $p = New-Object Diagnostics.Process
    try {
        $i = $p.StartInfo
        $i.FileName = $File
        $i.Arguments = $Arguments
        $i.UseShellExecute = $false
        $i.CreateNoWindow = $true
        $i.RedirectStandardInput = $true
        $i.RedirectStandardOutput = $true
        $i.RedirectStandardError = $true
        $null = $p.Start()
        $p.StandardInput.Close()
        $out = $p.StandardOutput.ReadToEndAsync()
        $err = $p.StandardError.ReadToEndAsync()
        if ($p.WaitForExit($TimeoutSec * 1000)) { $r.Code = $p.ExitCode }
        else { $r.TimedOut = $true; $p.Kill() }
        $null = [Threading.Tasks.Task]::WaitAll([Threading.Tasks.Task[]]@($out, $err), 3000)
        if ($out.IsCompleted) { $r.Text = "$($out.Result)" }
        if ($err.IsCompleted) { $r.Text += "$($err.Result)" }
    }
    catch { $r.Text += ' ' + (Get-RootError $_.Exception).Message }
    finally { $p.Dispose() }
    $r.Text = ($r.Text -replace '\s+', ' ').Trim()
    $short = $r.Text; if ($short.Length -gt 200) { $short = $short.Substring(0, 200) }
    Add-LogLine "  tool $([IO.Path]::GetFileName($File)) $Arguments -> $($r.Code) $short"
    return $r
}

function Get-Minutes {
    # Minutes since the script was started. Unlike the clock of the PC, this never jumps when the time is corrected.
    return $script:Clock.Elapsed.TotalMinutes
}

function Initialize-WindowsCall {
    # Makes three functions of Windows usable: staying awake, and reading and changing how the window reacts to the mouse.
    if ('OfficeSetup.Win' -as [type]) { return }
    $dll = '[System.Runtime.InteropServices.DllImport("kernel32.dll")] public static extern'
    Add-Type -Namespace OfficeSetup -Name Win -MemberDefinition "$dll uint SetThreadExecutionState(uint flags); $dll System.IntPtr GetStdHandle(int id); $dll bool GetConsoleMode(System.IntPtr h, out uint mode); $dll bool SetConsoleMode(System.IntPtr h, uint mode);"
}

function Set-KeepAwake([bool]$On) {
    # Stops Windows from going to sleep during the long steps. Nice to have: failing is no problem.
    try {
        if (-not $On -and -not ('OfficeSetup.Win' -as [type])) { return }
        Initialize-WindowsCall
        $flags = [uint32]2147483648                      # back to normal
        if ($On) { $flags = [uint32]2147483649 }         # stay awake
        $null = [OfficeSetup.Win]::SetThreadExecutionState($flags)
        $script:Awake = $On
    }
    catch { Add-LogLine "  keep-awake is not available: $($_.Exception.Message)" }
}

function Set-MouseMarking([bool]$On) {
    # A mouse click into the window starts marking text, and Windows pauses the script until Esc is pressed. So this is
    # switched off while the script works, and back to what it was at the end. Nice to have: failing is no problem.
    try {
        if ($On -and $null -eq $script:MouseMode) { return }
        Initialize-WindowsCall
        $h = [OfficeSetup.Win]::GetStdHandle(-10)
        if ($On) { $null = [OfficeSetup.Win]::SetConsoleMode($h, $script:MouseMode); $script:MouseMode = $null; return }
        $m = [uint32]0
        if (-not [OfficeSetup.Win]::GetConsoleMode($h, [ref]$m) -or -not ($m -band 64)) { return }                 # no window, or already off
        if ([OfficeSetup.Win]::SetConsoleMode($h, [uint32](($m -bor 128) - 64))) { $script:MouseMode = [uint32]($m -bor 128) }
    }
    catch { Add-LogLine "  the mouse setting of the window is not available: $($_.Exception.Message)" }
}

function Expand-Cab([string]$Cab, [string]$Filter, [string]$To) {
    # Unpacks files from a .cab with Windows' own expand.exe and returns them.
    $null = Remove-Path $To
    New-Folder $To
    $null = Invoke-Tool "$script:Sys32\expand.exe" ('"{0}" -F:{1} "{2}"' -f $Cab, $Filter, $To) 180
    return @(Get-ChildItem -LiteralPath $To -Recurse -File -ErrorAction SilentlyContinue)
}

# ==================================================================================================
#  Internet
# ==================================================================================================
function New-WebRequest([string]$Url, [int]$TimeoutSec) {
    $now = [int][Net.ServicePointManager]::SecurityProtocol
    if ($now -ne 0 -and -not ($now -band 3072)) { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]($now -bor 3072) }   # allow TLS 1.2
    $q = [Net.WebRequest]::Create($Url)
    $q.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
    $q.Timeout = $TimeoutSec * 1000
    $q.ReadWriteTimeout = 60000
    $q.CachePolicy = New-Object Net.Cache.HttpRequestCachePolicy ([Net.Cache.HttpRequestCacheLevel]::NoCacheNoStore)
    if ($q.Proxy) { $q.Proxy.Credentials = [Net.CredentialCache]::DefaultCredentials }
    return $q
}

function Get-WebReason($Exception) {
    # Turns a network error into plain words.
    $e = Get-RootError $Exception
    $o = @{ Kind = 'other'; Status = 0; Why = "$($e.Message)" }
    $state = ''
    if ($e -is [Net.WebException]) {
        $state = "$($e.Status)"
        if ($e.Response) { try { $o.Status = [int]$e.Response.StatusCode } catch { $o.Status = 0 } }
    }
    $x = $e
    while ($x) {
        if ($x.GetType().Name -eq 'AuthenticationException') { $state = 'SecureChannelFailure' }
        if ($x -is [Net.Sockets.SocketException]) {
            $s = "$($x.SocketErrorCode)"
            if ($s -match 'HostNotFound|NoData|TryAgain') { $state = 'NameResolutionFailure' }
            elseif ($s -eq 'TimedOut') { $state = 'Timeout' }
            elseif ($s -match 'Refused|Unreachable|AccessDenied|NetworkDown') { $state = 'ConnectFailure' }
            elseif ($s -match 'Reset|Aborted') { $state = 'ReceiveFailure' }
        }
        $x = $x.InnerException
    }
    if ($o.Status -eq 407) { $o.Kind = 'proxylogin'; $o.Why = 'the proxy server of this network asks for a sign-in' }
    elseif ($o.Status -eq 403 -or $o.Status -eq 451) { $o.Kind = 'blocked'; $o.Why = "access was refused (code $($o.Status)), usually by a filter in the network" }
    elseif ($o.Status -eq 404) { $o.Kind = 'missing'; $o.Why = 'the file does not exist on the server (code 404)' }
    elseif ($o.Status -ge 500) { $o.Kind = 'server'; $o.Why = "the server has a temporary problem (code $($o.Status))" }
    elseif ($state -match 'ProxyNameResolutionFailure|RequestProhibitedByProxy') { $o.Kind = 'proxy'; $o.Why = 'the proxy server that is set in Windows does not work' }
    elseif ($state -eq 'NameResolutionFailure') { $o.Kind = 'dns'; $o.Why = 'the server name was not found (no internet, or a DNS problem)' }
    elseif ($state -eq 'Timeout') { $o.Kind = 'timeout'; $o.Why = 'the server did not answer in time' }
    elseif ($state -match 'TrustFailure|SecureChannelFailure') { $o.Kind = 'tls'; $o.Why = 'a secure connection was not possible (wrong date or time, or a program that inspects web traffic)' }
    elseif ($state -eq 'ConnectFailure') { $o.Kind = 'connect'; $o.Why = 'the connection was refused or blocked' }
    elseif ($state -match 'ReceiveFailure|ConnectionClosed|KeepAliveFailure|SendFailure|PipelineFailure' -or $e -is [IO.IOException]) { $o.Kind = 'dropped'; $o.Why = 'the connection was interrupted' }
    return $o
}

function Get-NetFix([string]$Kind) {
    $f = @()
    switch ($Kind) {
        'portal' { $f += 'Open any web page in a browser. This Wi-Fi seems to want a sign-in or an "Accept" click first (hotel, cafe, school).' }
        'proxylogin' { $f += 'This network needs a sign-in for downloads, which Office setup cannot do. Use another network, for example a phone hotspot.' }
        'server' { $f += 'This is a problem on Microsoft''s side. Wait 15 minutes and try again.' }
        'tls' { $f += 'Check the clock: Settings > Time & language > Date & time > Sync now.' }
        default { $f += 'Open any web page in a browser. If that fails too, restart the router and check the cable or Wi-Fi.' }
    }
    $f += 'Turn off any VPN. At home, also open Settings > Network & internet > Proxy and set "Use a proxy server" to Off.'
    $f += 'If you use a security program other than Windows Security (Norton, McAfee, Avast, ...), pause its firewall and web protection until the download is done.'
    $f += 'Still not working? Use another connection, for example a phone hotspot (about 3.6 GB), or save the files on another PC and bring the folder on a USB drive.'
    return $f
}

function Get-ServerTime($Headers) {
    try {
        $style = [Globalization.DateTimeStyles]'AssumeUniversal, AdjustToUniversal'
        $t = [datetime]::ParseExact("$($Headers['Date'])", 'r', $script:Inv, $style)
        $age = 0
        if ([int]::TryParse("$($Headers['Age'])", [ref]$age)) { $t = $t.AddSeconds($age) }
        return $t
    }
    catch { return $null }
}

function Get-Web {
    # Fetches a small file. Never throws: the result says in plain words what went wrong.
    param([string]$Url, [int]$MaxMB = 40, [int]$TimeoutSec = 25)
    $r = New-Object psobject -Property @{ Ok = $false; Status = 0; Bytes = $null; Skew = $null; Why = ''; Kind = '' }
    $resp = $null; $in = $null
    $mem = New-Object IO.MemoryStream
    try {
        $resp = (New-WebRequest $Url $TimeoutSec).GetResponse()
        $r.Status = [int]$resp.StatusCode
        $t = Get-ServerTime $resp.Headers
        if ($t) { $r.Skew = ([datetime]::UtcNow - $t).TotalMinutes }        # how far this PC's clock is ahead
        $in = $resp.GetResponseStream()
        $buf = New-Object byte[] 65536
        while (($n = $in.Read($buf, 0, $buf.Length)) -gt 0) {
            $mem.Write($buf, 0, $n)
            if ($mem.Length -gt $MaxMB * 1MB) { throw 'the answer is much larger than expected' }
        }
        if ($resp.ContentLength -gt 0 -and $mem.Length -ne $resp.ContentLength) { $r.Kind = 'dropped'; throw 'the connection was interrupted' }
        $r.Bytes = $mem.ToArray()
        $r.Ok = $true
    }
    catch {
        $i = Get-WebReason $_.Exception
        if (-not $r.Kind) { $r.Kind = $i.Kind }
        if ($i.Status) { $r.Status = $i.Status }
        $r.Why = $i.Why
    }
    finally {
        if ($in) { $in.Dispose() }
        if ($resp) { $resp.Close() }
        $mem.Dispose()
    }
    $size = 0; if ($r.Bytes) { $size = $r.Bytes.Length }
    Add-LogLine "  web $Url -> ok=$($r.Ok) code=$($r.Status) bytes=$size $($r.Kind) $($r.Why)"
    return $r
}

function Test-Cabinet($Bytes) { return ($Bytes -and $Bytes.Length -gt 100 -and $Bytes[0] -eq 77 -and $Bytes[1] -eq 83 -and $Bytes[2] -eq 67 -and $Bytes[3] -eq 70) }   # starts with "MSCF"

function Test-Internet {
    # Asks Microsoft's servers for small files: the ordinary and the secure address, and the file list.
    $r = New-Object psobject -Property @{ Http = $false; Https = $false; List = $false; Skew = $null; Latest = ''; Why = ''; Kind = '' }
    $url = "$script:Cdn/Office/Data/v64.cab"
    $a = $null; $b = $null
    Write-Live '       Testing the connection to Microsoft...'
    foreach ($try in 1, 2) {
        $a = Get-Web "http://$url"
        $b = Get-Web "https://$url"
        $r.Http = $a.Ok -and (Test-Cabinet $a.Bytes)
        $r.Https = $b.Ok -and (Test-Cabinet $b.Bytes)
        if ($r.Http -or $r.Https) { break }
        if ($try -eq 1) {
            if ($a.Kind -eq 'dns') { $null = Invoke-Tool "$script:Sys32\ipconfig.exe" '/flushdns' 20 }
            Start-Sleep -Seconds 3
        }
    }
    $r.Skew = $a.Skew; if ($null -eq $r.Skew) { $r.Skew = $b.Skew }
    if ($r.Http -or $r.Https) {
        $file = Join-Path $script:Work 'latest.cab'
        $bytes = $a.Bytes; if (-not $r.Http) { $bytes = $b.Bytes }
        [IO.File]::WriteAllBytes($file, $bytes)
        $sig = Test-MicrosoftFile $file
        if ($sig.Ok) { $r.Latest = Get-CabVersion $file } else { $r.Why = "the file from the server was refused because $($sig.Why)" }
        if ($r.Latest) { $r.List = [bool](Get-OnlineNames $r.Latest) }
    }
    elseif ($a.Ok) { $r.Kind = 'portal'; $r.Why = 'the network answered with a web page instead of Microsoft''s file' }
    else { $r.Kind = $a.Kind; $r.Why = $a.Why }
    Clear-Live
    return $r
}

function Save-Url {
    # Downloads a big file. After an interruption it continues where it stopped, also in a later run.
    param([string]$Url, [string]$OutFile, [string]$Sha256 = '', [string]$Label = '')
    $part = $OutFile + '.part'
    $name = [IO.Path]::GetFileName($OutFile)
    $wait = @(3, 5, 10, 20, 30, 45, 60, 60, 60)
    $fails = 0; $fresh = 0; $again = 0
    New-Folder ([IO.Path]::GetDirectoryName($OutFile))
    while ($true) {
        $have = [long]0
        if (Test-Path -LiteralPath $part) { $have = (Get-Item -LiteralPath $part -Force).Length }
        $start = $have; $total = [long]-1; $done = $false
        $why = 'the connection was interrupted'; $kind = 'dropped'
        $resp = $null; $in = $null; $fs = $null
        try {
            $q = New-WebRequest $Url 30
            if ($have -gt 0) { $q.AddRange($have) }
            $resp = $q.GetResponse()
            if ($have -gt 0 -and [int]$resp.StatusCode -eq 206) {
                if ("$($resp.Headers['Content-Range'])" -match '^bytes (\d+)-\d+/(\d+)$' -and [long]$Matches[1] -eq $have) { $total = [long]$Matches[2] }
                else { throw 'the server sent a different part of the file' }
                $fs = New-Object IO.FileStream($part, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::Read)
            }
            else {      # the server starts from the beginning
                if ($have -gt 0) { $again++ }
                $have = [long]0; $start = [long]0
                $total = [long]$resp.ContentLength
                $fs = New-Object IO.FileStream($part, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::Read)
            }
            $in = $resp.GetResponseStream()
            $buf = New-Object byte[] 262144
            $clock = [Diagnostics.Stopwatch]::StartNew(); $last = [long]0
            while (($n = $in.Read($buf, 0, $buf.Length)) -gt 0) {
                $fs.Write($buf, 0, $n)
                $have += $n
                if ($Label -and $clock.ElapsedMilliseconds - $last -gt 1500) {
                    $last = $clock.ElapsedMilliseconds
                    $speed = ($have - $start) / 1e6 / ($last / 1000)
                    $pct = ''; if ($total -gt 0) { $pct = '{0:N0}% of ' -f (100 * $have / $total) }
                    Write-Live ('       {0}: {1}{2:N0} MB   {3:N1} MB per second' -f $Label, $pct, ([Math]::Max($total, $have) / 1e6), $speed)
                    if ($script:Awake) { Set-KeepAwake $true }
                }
            }
            $fs.Flush()
            $done = ($total -lt 0 -or $have -eq $total)
        }
        catch {
            $root = Get-RootError $_.Exception
            if ($root.HResult -eq -2147024784 -or $root.HResult -eq -2147024857) {      # disk full
                if ($fs) { $fs.Dispose(); $fs = $null }
                Stop-Script -Id 'DISK-FULL' -Problem "The drive with the folder $([IO.Path]::GetDirectoryName($OutFile)) is full." -Fix (Get-DiskFix)
            }
            $i = Get-WebReason $_.Exception
            $why = $i.Why; $kind = $i.Kind
            if ($i.Status -eq 416) {                                   # nothing left to send: the saved part is complete, or it does not fit
                if ("$($root.Response.Headers['Content-Range'])" -match '/(\d+)$' -and [long]$Matches[1] -eq $have) { $done = $true } else { $null = Remove-Path $part }
            }
        }
        finally {
            if ($in) { $in.Dispose() }
            if ($fs) { $fs.Dispose() }
            if ($resp) { $resp.Close() }
        }
        if ($done) {
            if ($Sha256 -and (Get-Sha256 $part "Checking $name") -ne $Sha256) {
                $null = Remove-Path $part
                $fresh++
                Add-LogLine "  $name arrived damaged (attempt $fresh)"
                if ($fresh -ge 3) {
                    Stop-Script -Id 'DOWNLOAD-DAMAGED' -Problem "The file $name arrives damaged every time." -Fix @(
                        'A security program or the network is changing the file on its way. Pause security programs other than Windows Security.',
                        'Use another connection, for example a phone hotspot. Then run this script again.')
                }
                Write-Status WARN "$name arrived damaged. Downloading it again."
                continue
            }
            if (-not (Remove-Path $OutFile)) { Stop-Script -Id 'FILE-LOCKED' -Problem "The file $OutFile is in use by another program." -Fix @('Restart the PC and run this script again.') }
            Invoke-Patiently $part { [IO.File]::Move($part, $OutFile) }
            $script:Fetched[$OutFile] = 1 + $script:Fetched[$OutFile]
            Add-LogLine "  saved $name ($have bytes)"
            return
        }
        if ($have - $start -ge 1MB) { $fails = 0 }
        $fails++
        Add-LogLine "  $name interrupted at $have of $total bytes: $why (failure $fails in a row)"
        if ($kind -eq 'missing' -or $fails -gt $wait.Count -or $again -ge 5) {
            Stop-Script -Id 'DOWNLOAD-FAILED' -Problem "The file $name could not be downloaded: $why." -Fix (@(Get-NetFix $kind) + 'Then run this script again. It continues where it stopped.')
        }
        $sec = $wait[$fails - 1]
        Write-Status WARN ("Download interrupted: {0}. Continuing in {1} seconds from {2:N0} MB." -f $why, $sec, ($have / 1e6))
        Start-Sleep -Seconds $sec
    }
}

# ==================================================================================================
#  Checking files
# ==================================================================================================
function Test-MicrosoftFile([string]$Path) {
    # Ok only when Windows confirms the signature AND the signer is Microsoft Corporation AND the
    # signature leads to a Microsoft root certificate.
    $r = New-Object psobject -Property @{ Ok = $false; Why = ''; Signer = ''; Root = '' }
    try {
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { $r.Why = 'the file is missing'; return $r }
        $s = Get-AuthenticodeSignature -LiteralPath $Path
        if ("$($s.Status)" -ne 'Valid') { $r.Why = "its signature is not valid ($($s.Status))"; return $r }
        $c = $s.SignerCertificate
        $r.Signer = $c.Subject
        if ($c.Subject -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') { $r.Why = "it is signed by someone else: $($c.Subject)"; return $r }
        $chain = New-Object Security.Cryptography.X509Certificates.X509Chain
        $chain.ChainPolicy.RevocationMode = [Security.Cryptography.X509Certificates.X509RevocationMode]::NoCheck
        $chain.ChainPolicy.UrlRetrievalTimeout = [TimeSpan]::FromSeconds(5)
        try {       # the certificates inside the file complete the chain, also without internet
            $inside = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
            $inside.Import($Path)
            $chain.ChainPolicy.ExtraStore.AddRange($inside)
        }
        catch { Write-Verbose 'only the certificates of Windows are used' }
        $null = $chain.Build($c)
        $last = $chain.ChainElements[$chain.ChainElements.Count - 1].Certificate
        if ($last.Subject -eq $last.Issuer) {
            $r.Root = $last.Subject
            if ($last.Subject -notmatch '^CN=Microsoft [^,]*Root') { $r.Why = "its certificate does not come from Microsoft: $($last.Subject)"; return $r }
        }
        else {      # offline, Windows may not find the certificate in the middle of the chain
            $r.Root = "not shown by Windows; issued by $($c.Issuer)"
            if ($c.Issuer -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') { $r.Why = "its certificate was issued by $($c.Issuer)"; return $r }
        }
        $r.Ok = $true
    }
    catch { $r.Why = "the signature could not be checked: $($_.Exception.Message)" }
    return $r
}

function Test-SetupExe([string]$Path) {
    $r = Test-MicrosoftFile $Path
    if ($r.Ok) {
        $v = [Diagnostics.FileVersionInfo]::GetVersionInfo($Path)
        if ("$($v.OriginalFilename)" -ne 'Bootstrapper.exe') { $r.Ok = $false; $r.Why = "it is a different Microsoft program ($($v.OriginalFilename))" }
    }
    return $r
}

function Get-Sha256([string]$Path, [string]$Label) {
    # SHA-256 checksum with progress. Unchanged files are only calculated once per run.
    $f = Get-Item -LiteralPath $Path -Force
    $key = "$($f.FullName)|$($f.Length)|$($f.LastWriteTimeUtc.Ticks)"
    if ($script:Hashes.ContainsKey($key)) { return $script:Hashes[$key] }
    $sha = New-Object Security.Cryptography.SHA256CryptoServiceProvider
    $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read, 1048576)
    try {
        $buf = New-Object byte[] 4194304
        $sum = [long]0; $clock = [Diagnostics.Stopwatch]::StartNew(); $last = 0
        while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) {
            $null = $sha.TransformBlock($buf, 0, $n, $null, 0)
            $sum += $n
            if ($clock.ElapsedMilliseconds - $last -gt 1000) { $last = $clock.ElapsedMilliseconds; Write-Live ('       {0}: {1:N0}%' -f $Label, (100 * $sum / $f.Length)) }
        }
        $null = $sha.TransformFinalBlock($buf, 0, 0)
        $hex = [BitConverter]::ToString($sha.Hash) -replace '-', ''
    }
    finally { $fs.Dispose(); $sha.Dispose(); Clear-Live }
    $script:Hashes[$key] = $hex
    return $hex
}

function Get-CabVersion([string]$Cab) {
    # The Office version (16.0.x.y) that a v64.cab file describes, or nothing.
    foreach ($f in (Expand-Cab $Cab 'VersionDescriptor.xml' (Join-Path $script:Work 'version'))) {
        $t = [IO.File]::ReadAllText($f.FullName)
        if ($t -match '<Available\b[^>]*\bI640Version="(16\.0\.\d+\.\d+)"') { return $Matches[1] }
        $v = @([regex]::Matches($t, '"(16\.0\.\d{5}\.\d{5})"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object { [version]$_ })      # if Microsoft changes the layout
        if ($v.Count) { return $v[$v.Count - 1] }
    }
    return ''
}

function Get-OnlineNames([string]$Version) {
    # Microsoft's own list of the files that belong to this version. Names are relative to Office\Data.
    $w = Get-Web ($script:ListUrl -f $Version)
    if (-not $w.Ok) { return }
    try {
        $j = [Text.Encoding]::UTF8.GetString($w.Bytes) | ConvertFrom-Json
        foreach ($f in $j.files) {
            if ($f.languageType -eq 'proofingonly') { continue }
            $n = (($f.relativePath + $f.name) -replace '^/office/data/', '') -replace '/', '\'
            if ($n -match '^[\w.\\-]+$' -and $n -notmatch '\.\.') { $n }
        }
    }
    catch { Add-LogLine "  the file list could not be read: $($_.Exception.Message)" }
}

function Get-FileNames([string]$Root, [string]$Version) {
    # Which files must be there: Microsoft's list, else the list saved with the files, else the built-in list.
    if ($script:Net -and $script:Net.List) {
        $n = @(Get-OnlineNames $Version)
        if ($n.Count -ge 5) { return $n }
    }
    $saved = Join-Path $Root 'File list.txt'
    if (Test-Path -LiteralPath $saved) {
        $n = @([IO.File]::ReadAllLines($saved) | Where-Object { $_ -match '^[\w.\\-]+$' })
        if ($n.Count -ge 5 -and ($n -match [regex]::Escape($Version))) { return $n }
    }
    'v64.cab', "v64_$Version.cab"
    foreach ($n in 'a640_exp.cab', 's640.cab', 'i640.cab', 'i640.cab.cat', 'stream.x64.x-none.dat', 'stream.x64.x-none.dat.cat', 'sa640.cab',
        'stream.x64.x-none.arm64x.dat', 'stream.x64.x-none.arm64x.dat.cat', 'i641033.cab', 's641033.cab', 'stream.x64.en-us.dat', 'stream.x64.en-us.dat.cat') { "$Version\$n" }
}

function Test-OfficeFiles([string]$Root) {
    # Checks a folder with Office files completely: nothing missing, every small file signed by
    # Microsoft, every big file identical to the checksum in Microsoft's signed files.
    $r = New-Object psobject -Property @{ Ok = $false; Version = ''; Bad = @{}; Hash = @{}; Error = '' }
    $data = Join-Path $Root 'Office\Data'
    try {
        $v64 = Join-Path $data 'v64.cab'
        $sig = Test-MicrosoftFile $v64
        if ($sig.Ok) { $r.Version = Get-CabVersion $v64; if (-not $r.Version) { $sig.Why = 'its version cannot be read' } }
        if (-not $r.Version) { $r.Bad['v64.cab'] = $sig.Why; return $r }
        $dir = Join-Path $data $r.Version
        $names = @(Get-FileNames $Root $r.Version)
        foreach ($n in $names) {
            $p = Join-Path $data $n
            if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { $r.Bad[$n] = 'missing' }
            elseif ($n -match '\.(cab|cat)$') {
                $s = Test-MicrosoftFile $p
                if ($s.Ok) { continue }
                # Two complete downloads and still no clear answer about a .cat file: then the check is the
                # problem, not the file. Microsoft's setup.exe checks these files again before it uses them.
                if ($n -match '\.cat$' -and -not $s.Signer -and $script:Fetched[$p] -ge 2) { Add-LogLine "  accepted after two downloads: $n - $($s.Why)" }
                else { $r.Bad[$n] = $s.Why }
            }
        }
        foreach ($cab in @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 's*.cab' })) {
            if ($r.Bad.ContainsKey("$($r.Version)\$($cab.Name)")) { continue }
            foreach ($h in (Expand-Cab $cab.FullName '*.hash' (Join-Path $script:Work 'hash'))) {
                $t = [Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($h.FullName)) -replace "`0", ''
                if ($t -match '[0-9A-Fa-f]{64}') { $r.Hash["$($r.Version)\$($h.BaseName).dat"] = $Matches[0].ToUpperInvariant() }
            }
        }
        foreach ($n in ($names -match '\.dat$')) {
            if ($r.Bad.ContainsKey($n)) { continue }
            if (-not $r.Hash.ContainsKey($n)) { $r.Bad[$n] = 'its checksum was not found'; continue }
            try { if ((Get-Sha256 (Join-Path $data $n) "Checking $(Split-Path $n -Leaf)") -ne $r.Hash[$n]) { $r.Bad[$n] = 'incomplete or damaged' } }
            catch { $r.Bad[$n] = "cannot be read: $((Get-RootError $_.Exception).Message)" }
        }
        $r.Ok = ($r.Bad.Count -eq 0)
    }
    catch { $r.Error = (Get-RootError $_.Exception).Message; $r.Bad['(reading)'] = $r.Error }
    finally { foreach ($k in $r.Bad.Keys) { Add-LogLine "  file check: $k - $($r.Bad[$k])" } }
    return $r
}

# ==================================================================================================
#  Checks before the installation
# ==================================================================================================
function Get-DiskFix {
    return @('Open Settings > System > Storage > Temporary files, tick what you do not need and click "Remove files".',
        'Empty the Recycle Bin and move large files (videos, old downloads) to another drive.')
}

function Get-WindowsFacts {
    $k = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $f = @{ Build = 0; Edition = "$(Get-Reg $k 'EditionID')"; Release = "$(Get-Reg $k 'DisplayVersion')"; Ram = 0; Antivirus = '' }
    if ("$(Get-Reg $k 'CurrentBuildNumber')" -match '^\d+$') { $f.Build = [int]$Matches[0] }
    $f.Arch = "$(Get-Reg 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Environment' 'PROCESSOR_ARCHITECTURE')".ToUpperInvariant()
    try { $f.Ram = [Math]::Round((Get-CimInstance Win32_ComputerSystem -OperationTimeoutSec 20).TotalPhysicalMemory / 1GB) } catch { Add-LogLine '  memory size not available' }
    try { $f.Antivirus = (@(Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct -OperationTimeoutSec 20 | ForEach-Object { $_.displayName }) | Select-Object -Unique) -join ', ' } catch { Add-LogLine '  antivirus name not available' }
    return $f
}

function Assert-Windows {
    $w = Get-WindowsFacts
    $name = switch -Regex ($w.Edition) { '^Core' { 'Home'; break } '^Professional$' { 'Pro'; break } default { $w.Edition } }
    $ver = 'Windows 11'; if ($w.Build -lt 22000) { $ver = 'Windows 10 or older' }
    $text = "$ver $name $($w.Release) (build $($w.Build)), $($w.Arch), $($w.Ram) GB memory"
    if ($w.Build -gt 0 -and $w.Build -lt 19041) {
        Stop-Script -Id 'WINDOWS-TOO-OLD' -Problem "This PC runs an old Windows version (build $($w.Build)). $script:Title needs a current Windows." -Fix @('Open Settings > Windows Update, install everything, restart, and run this script again.')
    }
    if ($w.Arch -and $w.Arch -notmatch '^(AMD64|ARM64)$') {
        Stop-Script -Id 'WINDOWS-32-BIT' -Problem "This is a 32-bit Windows ($($w.Arch)). This script installs the 64-bit Office, which needs a 64-bit Windows." -Fix @('Use a PC with 64-bit Windows 11. (Windows 11 is always 64-bit.)')
    }
    if ($w.Build -lt 22000) {
        Write-Status WARN "$text. This script was made for Windows 11. Microsoft also supports $script:Title on Windows 10."
        if (-not $CheckOnly -and -not (Confirm-Yes 'Continue anyway?')) { Stop-Script -Id 'CANCELLED' -Code 2 -Problem 'You chose not to continue. Nothing was changed.' }
    }
    else { Write-Status OK "Windows: $text" }
    if ($w.Arch -eq 'ARM64') { Write-Status INFO 'This is an ARM PC. Microsoft provides the 64-bit Office for it, and that is what will be installed.' }
    if ($w.Edition -and $name -notmatch '^(Home|Pro)$') { Write-Status INFO "This Windows edition ($($w.Edition)) is neither Home nor Pro. Office should still work." }
    if ($w.Ram -gt 0 -and $w.Ram -lt 4) { Write-Status WARN "Microsoft asks for 4 GB of memory, this PC has $($w.Ram) GB. Office may be slow." }
    if ($w.Antivirus) { Add-LogLine "  security programs: $($w.Antivirus)" }
    try {
        $b = @(Get-CimInstance Win32_Battery -OperationTimeoutSec 20)[0]
        if ($b -and $b.BatteryStatus -in 1, 4, 5) { Write-Status WARN "This PC runs on battery ($($b.EstimatedChargeRemaining)%). Please plug it in: losing power during the installation can damage it." }
    }
    catch { Add-LogLine '  battery state not available' }
}

function Assert-Clock {
    $seen = @{ Tests = 0 }
    $far = {
        if ($seen.Tests -gt 0) { $script:Net = Test-Internet }
        $seen.Tests++
        $now = (Get-Date).ToUniversalTime()
        $bad = if ($null -ne $script:Net.Skew) { [Math]::Abs($script:Net.Skew) -gt 1440 } else { $now -lt [datetime]'2026-12-01' -or $now.Year -gt 2040 }
        if ($bad) {
            @{ Id = 'CLOCK-WRONG'; Problem = "The date or time of this PC is wrong: it says $((Get-Date).ToString('d MMMM yyyy HH:mm', $script:Inv)). With a wrong date Windows cannot make secure connections or check signatures."
                Fix = @('Open Settings > Time & language > Date & time.', 'Turn on "Set time automatically", check the time zone and click "Sync now".') }
        }
    }
    if ($null -eq $script:Net.Skew) {
        if (Resolve-Problem $far) { Write-Status OK "Date and time look plausible: $((Get-Date).ToString('d MMMM yyyy HH:mm', $script:Inv)) (no internet, so not compared)" }
        return
    }
    if ([Math]::Abs($script:Net.Skew) -gt 10) {
        Write-Status WARN ('The clock of this PC differs from the internet time by {0:N0} minutes.' -f [Math]::Abs($script:Net.Skew))
        if (Confirm-Yes 'Shall Windows set the clock from the internet now?') {
            try { Start-Service w32time -ErrorAction Stop } catch { Add-LogLine "  time service: $($_.Exception.Message)" }
            $null = Invoke-Tool "$script:Sys32\w32tm.exe" '/resync /force' 60
            $script:Net = Test-Internet
            if ($null -ne $script:Net.Skew -and [Math]::Abs($script:Net.Skew) -gt 10) {
                # Windows itself corrects at most 15 hours. So the script sets the time that Microsoft's server
                # named, and lets Windows do the fine adjustment.
                try { $null = Set-Date -Date (Get-Date).AddMinutes(-$script:Net.Skew) -ErrorAction Stop; Add-LogLine '  Windows did not correct the clock, so the script set it' }
                catch { Add-LogLine "  the clock could not be set: $($_.Exception.Message)" }
                $null = Invoke-Tool "$script:Sys32\w32tm.exe" '/resync /force' 60
                $script:Net = Test-Internet
            }
        }
    }
    if (-not (Resolve-Problem $far)) { return }
    if ($null -eq $script:Net.Skew -or [Math]::Abs($script:Net.Skew) -le 10) { Write-Status OK "Date and time are correct: $((Get-Date).ToString('d MMMM yyyy HH:mm', $script:Inv))" }
    else { Write-Status WARN ('The clock is still wrong by {0:N0} minutes. The installation can continue. When it is finished, please correct the clock in Settings > Time & language > Date & time.' -f [Math]::Abs($script:Net.Skew)) }
}

function Assert-Disk([string]$Root, [int]$LoadMB) {
    # LoadMB = how much still has to be downloaded to the drive of $Root.
    $test = {
        $sys = [IO.Path]::GetPathRoot("$env:SystemRoot"); $src = [IO.Path]::GetPathRoot($Root)
        $install = 0; if (-not $DownloadOnly) { $install = $script:InstallGB }
        $load = 0; if ($LoadMB -gt 0) { $load = [Math]::Round($LoadMB / 1000 + 0.5, 1) }
        $need = [ordered]@{}
        $need[$sys] = $install
        if ($need.Contains($src)) { $need[$src] += $load } else { $need[$src] = $load }
        foreach ($d in @($need.Keys)) {
            if ($need[$d] -le 0) { continue }
            $free = Get-FreeGB $d
            if ($null -eq $free) { Add-LogLine "  free space of $d is unknown"; continue }
            if ($free -lt $need[$d]) {
                return @{ Id = 'DISK-SPACE'; Problem = "Drive $d has $free GB free, but $($need[$d]) GB are needed (still to download: $load GB, installation: $install GB)."; Fix = (Get-DiskFix) }
            }
            $diskText.Add("drive $d has $free GB free, $($need[$d]) GB needed")
        }
    }
    $diskText = New-Object 'Collections.Generic.List[string]'
    if ((Resolve-Problem $test) -and $diskText.Count) { Write-Status OK ('Free space: ' + (@($diskText | Select-Object -Last 2 | Select-Object -Unique) -join '; ')) }
}

function Get-PendingRestart {
    # Reasons why Windows wants a restart. "Strong" ones really get in the way of an installation.
    $r = @{ Strong = @(); Weak = @() }
    if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $r.Strong += 'Windows components' }
    if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $r.Strong += 'Windows Update' }
    $value = Get-Reg 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' 'PendingFileRenameOperations'
    $names = @($value | Where-Object { "$_" -match '\S' })
    if (($names -join '|') -match 'Microsoft Office|ClickToRun') { $r.Strong += 'Office files that are replaced or deleted at the next start' }
    elseif ($names) { $r.Weak += 'files that are replaced at the next start' }
    $k = 'HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName'
    if ("$(Get-Reg "$k\ActiveComputerName" 'ComputerName')" -ne "$(Get-Reg "$k\ComputerName" 'ComputerName')") { $r.Weak += 'new PC name' }
    return $r
}

function Request-Restart([string]$Why) {
    # Offers a restart. Returns only when you want to continue without one.
    Write-Status WARN $Why
    if ($CheckOnly) { Write-Fix @('Restart the PC (Start > Power > Restart, not "Shut down").'); $script:Found++; return }
    for ($i = 0; $i -lt 5; $i++) {
        $a = Read-Answer 'Type R to restart now (recommended), C to continue without a restart, S to stop'
        if ($a -eq 'C') { return }
        if ($a -eq 'R') {
            if (-not (Confirm-Yes 'Save your work in all programs first. Restart now?')) { continue }
            $null = Invoke-Tool "$script:Sys32\shutdown.exe" '/r /t 15 /c "Restarting for the Office installation"' 20
            Stop-Script -Id 'RESTARTING' -Code 3 -Problem 'The PC restarts in a few seconds.' -Fix @("After the restart, run this script again. It continues where it stopped.")
        }
        if ($null -eq $a -or $a -eq 'S') { break }
    }
    Stop-Script -Id 'RESTART-NEEDED' -Code 3 -Problem 'Windows needs a restart before Office is installed.' -Fix @('Click Start > Power > Restart (not "Shut down").', 'Run this script again. It continues where it stopped.')
}

function Assert-NoPendingRestart {
    $r = Get-PendingRestart
    if ($r.Strong) { Request-Restart "Windows is waiting for a restart ($($r.Strong -join ', ')). Installing Office before that often fails." }
    elseif ($r.Weak) { Write-Status OK "No urgent restart is pending ($($r.Weak -join ', ') can wait)" }
    else { Write-Status OK 'No restart is pending' }
}

function Test-MsiBusy {
    # True while Windows Installer is installing or removing something.
    $m = $null
    try { $m = [Threading.Mutex]::OpenExisting('Global\_MSIExecute') }
    catch { return ((Get-RootError $_.Exception) -is [UnauthorizedAccessException]) }
    $free = $false
    try { $free = $m.WaitOne(0) } catch { $free = $true }      # an abandoned lock counts as free
    if ($free) { try { $m.ReleaseMutex() } catch { Add-LogLine '  installer lock was not held' } }
    $m.Dispose()
    return (-not $free)
}

function Get-BusyInstallers {
    # Other installers that are open or working. Office setup refuses to start next to them.
    $list = @()
    foreach ($p in @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(setup|officesetup)' })) {
        $path = ''; $file = ''; $line = ''
        try { $path = "$($p.Path)"; $file = "$([Diagnostics.FileVersionInfo]::GetVersionInfo($path).OriginalFilename)" } catch { Add-LogLine "  no details for process $($p.ProcessName)" }
        if ($file -ne 'Bootstrapper.exe' -and $p.ProcessName -notlike 'officesetup*') { continue }
        $text = "an Office installer ($($p.ProcessName).exe)"
        if ($script:Base -and $path -like "$script:Base\*") {
            $text = 'an installation from an earlier run of this script'
            try { $line = "$((Get-CimInstance Win32_Process -Filter "ProcessId=$($p.Id)" -OperationTimeoutSec 20).CommandLine)" } catch { Add-LogLine '  no command line available' }
            if ($line -match '/download' -and -not $CheckOnly) { Stop-Tree $p.Id; Add-LogLine '  ended a download that was left over from an earlier run'; continue }
        }
        $list += @{ Id = $p.Id; Text = $text; Setup = $true; Engine = $false }
    }
    $run = "$(Get-Reg $script:C2R 'ExecutingScenario')"
    if ($run -and @(Get-Process -Name OfficeClickToRun -ErrorAction SilentlyContinue).Count) { $list += @{ Id = 0; Text = "Office itself (task: $run)"; Setup = $false; Engine = $true } }
    if (Test-MsiBusy) { $list += @{ Id = 0; Text = 'Windows Installer (another program is being installed, updated or removed)'; Setup = $false; Engine = $false } }
    return $list
}

function Wait-OtherInstallers {
    # Waits until nothing else is installing. Asks what to do after 5 minutes in which nothing moved: offers to
    # close an old Office installer window, or to clear away an Office installation that hangs. (Windows starts
    # the Office service again after a restart, and it can then say "installing" forever without doing anything.)
    $clock = [Diagnostics.Stopwatch]::StartNew(); $all = [Diagnostics.Stopwatch]::StartNew(); $told = $false; $look = 0; $size = 0; $cpu = 0
    while ($true) {
        $busy = @(Get-BusyInstallers)
        if (-not $busy.Count) { Clear-Live; break }
        $text = @($busy | ForEach-Object { $_.Text } | Select-Object -Unique) -join ' and '
        if ($CheckOnly) { Write-Status WARN "Another installation is running: $text."; Write-Fix @('Wait until it is finished, or close its window.', 'If it never ends, start the script without -CheckOnly. It offers to clear away an Office installation that hangs.'); $script:Found++; return }
        if (-not $told) { $told = $true; Write-Status WARN "Another installation is open: $text. Only one can run at a time. Please finish it or close its window. The script waits for it." }
        if ($look++ % 10 -eq 0) {          # about every 30 seconds: does it still move?
            $s = Get-FolderMB "$env:ProgramFiles\Microsoft Office"; $c = Get-CpuSeconds 'OfficeClickToRun', 'Integrator', 'msiexec'
            if ($look -gt 1 -and ($s -ne $size -or $c - $cpu -gt 3)) { $clock.Restart() }
            $size = $s; $cpu = $c
        }
        if (($clock.Elapsed.TotalMinutes -lt 5) -and ($all.Elapsed.TotalMinutes -lt 20)) { Write-Live ('       Waiting for {0} ({1:N0} seconds)' -f $text, $all.Elapsed.TotalSeconds); Start-Sleep -Seconds 3; continue }
        $old = @($busy | Where-Object { $_.Setup })
        if ($old.Count -and (Confirm-Yes 'The other Office installer is still open. Shall I close it? Choose yes only if it shows an error or does nothing.')) {
            foreach ($o in $old) { Stop-Tree $o.Id }
            Start-Sleep -Seconds 3
            continue
        }
        if (-not $old.Count -and @($busy | Where-Object { $_.Engine }).Count -and -not @((Get-OfficeState).Items | Where-Object { $_.Kind -eq 'C2R' -and $_.Id -ne $script:Product }).Count) {
            Write-Status WARN 'An unfinished Office installation is still active, but it does not move any more.'
            if (Clear-OfficeRemains @{ Must = @(); Stay = @() }) { continue }
        }
        if (-not (Confirm-Yes 'Wait another 5 minutes?')) {
            Stop-Script -Id 'OTHER-INSTALL' -Problem "Another installation is still running: $text." -Fix @('Wait until it is finished, or restart the PC.', 'Run this script again. If it offers to clear away an unfinished Office installation, answer Y.',
                'If this comes back after a restart: uninstall the Office versions that you find in Settings > Apps > Installed apps, restart, and run this script again.')
        }
        $clock.Restart(); $all.Restart()
    }
    Write-Status OK 'No other installation is running'
}

function Assert-Services {
    # Office needs these Windows services. "Tweaking" programs sometimes switch them off.
    foreach ($s in @(@('msiserver', 'Windows Installer', 'Manual'), @('ClickToRunSvc', 'Microsoft Office Click-to-Run Service', 'Automatic'))) {
        if ((Get-Reg "HKLM:\SYSTEM\CurrentControlSet\Services\$($s[0])" 'Start') -ne 4) { continue }      # 4 = disabled
        Write-Status WARN "The Windows service '$($s[1])' is switched off, but Office needs it."
        if ($CheckOnly) { $script:Found++; continue }
        $fixed = $false
        if (Confirm-Yes 'Shall I switch it on?') {
            try { Set-Service -Name $s[0] -StartupType $s[2] -ErrorAction Stop; $fixed = $true; Write-Status OK "Service '$($s[1])' is switched on" }
            catch { Add-LogLine "  service: $($_.Exception.Message)" }
        }
        if (-not $fixed) {
            Stop-Script -Id 'SERVICE-OFF' -Problem "The Windows service '$($s[1])' is switched off." -Fix @('Press Windows+R, type services.msc and press Enter.', "Double-click '$($s[1])', set 'Startup type' to $($s[2]) and click OK.", 'Run this script again.')
        }
    }
}

function Get-OpenOfficeApps {
    $names = [ordered]@{ winword = 'Word'; excel = 'Excel'; powerpnt = 'PowerPoint'; onenote = 'OneNote'; onenotem = 'OneNote (icon near the clock)'; outlook = 'Outlook'; msaccess = 'Access'; mspub = 'Publisher'
        visio = 'Visio'; winproj = 'Project'; infopath = 'InfoPath'; lync = 'Skype for Business'; groove = 'OneDrive for Business (old)'; msouc = 'Office Upload Center'; graph = 'Microsoft Graph'; setlang = 'Office Language Preferences' }
    foreach ($p in @(Get-Process -Name @($names.Keys) -ErrorAction SilentlyContinue)) {
        New-Object psobject -Property @{ Id = $p.Id; Name = $names["$($p.ProcessName)".ToLowerInvariant()]; Window = ([int64]$p.MainWindowHandle -ne 0) }
    }
}

function Assert-OfficeClosed {
    # Office apps must be closed. The script never closes them without asking, to protect unsaved work.
    for ($i = 1; $i -le 20; $i++) {
        $open = @(Get-OpenOfficeApps)
        if (-not $open.Count) { Write-Status OK 'No Office apps are open'; return }
        $text = @($open | ForEach-Object { $_.Name } | Select-Object -Unique) -join ', '
        Write-Status WARN "These Office apps are open: $text. Save your work and close them."
        if ($CheckOnly) { $script:Found++; return }
        $a = Read-Answer 'Press Enter when they are closed. Type S to stop'
        if ($null -eq $a -or $a -match '^S') { break }
        Start-Sleep -Seconds 2
        $left = @(Get-OpenOfficeApps)
        if ($i -ge 2 -and $left.Count) {
            $text = @($left | ForEach-Object { $_.Name } | Select-Object -Unique) -join ', '
            if (Confirm-Yes "Still running: $text. It may be stuck in the background. Shall I end it? Unsaved work in it is lost.") {
                foreach ($p in $left) { $null = Invoke-Tool "$script:Sys32\taskkill.exe" "/PID $($p.Id) /F" 20 }
                Start-Sleep -Seconds 2
            }
        }
    }
    Stop-Script -Id 'OFFICE-OPEN' -Problem 'Office apps are still open.' -Fix @('Save your work and close all Office apps. If you see none, restart the PC.', 'Run this script again.')
}

# ---- country --------------------------------------------------------------------------------------
# In some countries Microsoft's installer refuses to work. Its message does not say so: "Command not
# supported. We can't continue because we weren't able to download a required file."
function Get-CountryName([string]$Code) {
    if (-not $Code) { return 'no country' }
    try { return (New-Object Globalization.RegionInfo $Code).EnglishName } catch { return "'$Code'" }
}

function Get-Region {
    # The two things that tell setup.exe where this PC is: the country set in Windows, and the country in
    # which Microsoft's server saw its internet address (setup.exe keeps that answer for hours).
    $k = 'HKCU:\Control Panel\International\Geo'
    $g = @{ Windows = "$(Get-Reg $k 'Name')".ToUpperInvariant(); Server = '' }
    if (-not $g.Windows) { $g.Windows = "$(@{ '203' = 'RU'; '29' = 'BY' }["$(Get-Reg $k 'Nation')"])" }          # the older way to note it
    if ("$(Get-Reg $script:Ecs 'CountryCode')" -match '\|([A-Za-z]{2})$') { $g.Server = $Matches[1].ToUpperInvariant() }
    $g.BadWindows = $script:NoGo -contains $g.Windows
    $g.BadServer = $script:NoGo -contains $g.Server
    return $g
}

function Get-RegionFix([string]$Country = 'that country', [string]$Cause = 'both') {
    $fix = @()
    if ($Cause -ne 'windows') {
        $fix += 'If a VPN, a proxy or a program that hides your location is switched on: turn it off now.'
        $fix += "If not, and the PC is not in ${Country}: connect it to another network, for example the hotspot of your phone."
    }
    if ($Cause -ne 'server') {
        $fix += "If the PC is not in ${Country}: open Settings > Time & language > Language & region, and choose the country you are in under 'Country or region'."
        $me = ''; try { $me = "$((Get-CimInstance Win32_ComputerSystem -OperationTimeoutSec 20).UserName)" -replace '^.*\\' } catch { Add-LogLine '  account not available' }
        if ($me -and $me -ne $env:USERNAME) { $fix += 'You allowed the script with the password of another account, so the setting of that account counts. Sign in to Windows with that account and change it there.' }
    }
    $fix += "If the PC really is in ${Country}: this is Microsoft's decision, and the script does not work around it. Ask Microsoft support (https://support.microsoft.com/contactus) or the seller of your license what is possible."
    return $fix
}

function Assert-Region {
    $ok = Resolve-Problem {
        $g = Get-Region
        if ($g.BadWindows) {
            $c = Get-CountryName $g.Windows
            @{ Id = 'REGION-BLOCKED'; Fix = (Get-RegionFix $c 'windows')
                Problem = "In Windows, $c is set as the country of this PC. Microsoft's installer refuses to work there. Its own message is misleading: 'Command not supported ... we weren't able to download a required file'." }
        }
    }
    if (-not $ok) { return }
    $g = Get-Region
    if (-not $g.BadServer) { Write-Status OK "Country: Microsoft's installer has no objection so far (set in Windows: $(Get-CountryName $g.Windows))"; return }
    $c = Get-CountryName $g.Server
    Write-Status WARN "When an Office installer last asked, Microsoft's server saw this PC in $c, because of its internet address. The installer then refuses to work. Its own message is misleading: 'Command not supported ... we weren't able to download a required file'."
    if ($CheckOnly) { Write-Fix (Get-RegionFix $c 'server'); $script:Found++ }
    else { Write-Status INFO "If a VPN is switched on, please turn it off now. The script lets the installer ask Microsoft again in step 3." }
}

# ---- proxy, blocked addresses, internet ----------------------------------------------------------
function Get-ProxyText {
    # Describes the proxy settings of Windows, or returns nothing when there is no proxy.
    $t = @()
    $k = 'Software\Microsoft\Windows\CurrentVersion\Internet Settings'
    foreach ($root in "HKCU:\$k", 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CurrentVersion\Internet Settings') {
        if ("$(Get-Reg $root 'ProxyEnable')" -eq '1') { $t += "proxy server $(Get-Reg $root 'ProxyServer')" }
        if (Get-Reg $root 'AutoConfigURL') { $t += "automatic proxy script $(Get-Reg $root 'AutoConfigURL')" }
    }
    $b = Get-Reg 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections' 'WinHttpSettings'
    if ($b -and $b.Length -gt 16 -and ($b[8] -band 2)) {
        $n = [BitConverter]::ToInt32([byte[]]$b, 12)
        if ($n -gt 0 -and 16 + $n -le $b.Length) { $t += "system proxy $([Text.Encoding]::ASCII.GetString([byte[]]$b, 16, $n))" }
    }
    return (($t | Select-Object -Unique) -join '; ')
}

function Repair-HostsFile {
    # Some "privacy" or activation tools block Microsoft's servers in the Windows hosts file.
    $file = "$script:Sys32\drivers\etc\hosts"
    $rule = '^\s*[0-9a-fA-F:.]+\s+.*\b(officecdn\.microsoft\.com|officeclient\.microsoft\.com|config\.office\.com)\b'
    $lines = @(); $enc = [Text.Encoding]::GetEncoding(28591)       # keeps every byte as it is
    try { $lines = @([IO.File]::ReadAllLines($file, $enc)) } catch { Add-LogLine "  hosts file not readable: $($_.Exception.Message)"; return }
    $hit = @($lines -match $rule)
    if (-not $hit.Count) { return }
    Write-Status WARN "A setting on this PC blocks Microsoft's Office servers (Windows 'hosts' file): $($hit -join ' | ')"
    if ($CheckOnly) { $script:Found++; return }
    if (-not (Confirm-Yes 'Shall I switch off these lines? A copy of the file is kept.')) {
        Stop-Script -Id 'HOSTS-BLOCKED' -Problem "The Windows 'hosts' file blocks Microsoft's Office servers." -Fix @("Remove the lines shown above from $file (open Notepad as administrator for that).", 'Run this script again.')
    }
    try {
        [IO.File]::Copy($file, "$file.before-office", $true)
        [IO.File]::SetAttributes($file, [IO.FileAttributes]::Normal)
        [IO.File]::WriteAllLines($file, [string[]]@($lines -replace $rule, '# $0'), $enc)
        $null = Invoke-Tool "$script:Sys32\ipconfig.exe" '/flushdns' 20
        $script:Net = Test-Internet
        Write-Status OK 'The blocking lines are switched off'
    }
    catch { Stop-Script -Id 'HOSTS-BLOCKED' -Problem "The Windows 'hosts' file blocks Microsoft's Office servers and could not be changed: $($_.Exception.Message)" -Fix @("Remove the lines shown above from $file yourself (open Notepad as administrator).", 'Run this script again.') }
}

function Write-NetResult {
    $proxy = Get-ProxyText
    if ($proxy) {
        if ($script:Net.Http) { Write-Status OK "Proxy: $proxy. Microsoft's server is reachable with it" }
        else { Write-Status WARN "Windows uses a proxy: $proxy. If you did not set this up yourself, it may be a leftover of a removed VPN or security program." }
    }
    else { Write-Status OK 'No proxy is set' }
    if ($script:Net.Http -and $script:Net.List) { Write-Status OK "officecdn.microsoft.com is reachable. Current Office version: $($script:Net.Latest)" }
    elseif ($script:Net.Http -or $script:Net.Https) { Write-Status WARN "officecdn.microsoft.com is reachable, but this network blocks a part that Microsoft's setup.exe needs. The script will use its own download method." }
    else { Write-Status WARN "officecdn.microsoft.com cannot be reached: $($script:Net.Why)." }
}

function Assert-Internet {
    # Needed only when files still have to be downloaded.
    $seen = @{ Tests = 0 }
    $null = Resolve-Problem {
        if ($seen.Tests -gt 0) { Write-Status INFO 'Testing the connection again...'; $script:Net = Test-Internet }
        $seen.Tests++
        if (-not ($script:Net.Http -or $script:Net.Https) -or -not $script:Net.Latest) {
            $why = $script:Net.Why; if (-not $why) { $why = 'the answer could not be read' }
            @{ Id = 'NO-CONNECTION'; Problem = "Microsoft's download server cannot be reached: $why."; Fix = (Get-NetFix $script:Net.Kind) }
        }
    }
}

# ==================================================================================================
#  Office that is already on this PC
# ==================================================================================================
function Get-InstalledPrograms {
    foreach ($r in @(@('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 64), @('HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall', 32))) {
        foreach ($k in @(Get-ChildItem -LiteralPath $r[0] -ErrorAction SilentlyContinue)) {
            try {
                New-Object psobject -Property @{ Key = $k.PSChildName; Path = $k.PSPath; Bits = $r[1]; Name = "$($k.GetValue('DisplayName'))"; Version = "$($k.GetValue('DisplayVersion'))"
                    Uninstall = "$($k.GetValue('UninstallString'))"; Hidden = ("$($k.GetValue('SystemComponent'))" -eq '1') }
            }
            catch { Add-LogLine "  unreadable program entry $($k.PSChildName)" }
        }
    }
}

function New-OfficeItem([string]$Kind, [string]$Id, [string]$Name, [int]$Bits, $Entry) {
    return (New-Object psobject -Property @{ Kind = $Kind; Id = $Id; Name = $Name; Bits = $Bits; Entry = $Entry })
}

function Get-OfficeState {
    # Everything of Office that is on this PC. Only reads, changes nothing.
    #   C2R   = modern Office (2016-2024, Microsoft 365)      OLD   = Office 2013 of the same type
    #   MSI   = older installer type (2007-2016)              PART  = single old components that block 64-bit Office
    #   STORE = Office from the Microsoft Store
    $s = New-Object psobject -Property @{ Items = @(); Bits = 0; Version = ''; Current = $false; Languages = @(); Remains = @() }
    $all = @(Get-InstalledPrograms)
    $cfg = "$script:C2R\Configuration"
    $ids = @("$(Get-Reg $cfg 'ProductReleaseIds')" -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $platform = "$(Get-Reg $cfg 'Platform')"
    if ($platform -eq 'x86') { $s.Bits = 32 } elseif ($platform) { $s.Bits = 64 }
    $s.Version = "$(Get-Reg $cfg 'VersionToReport')"
    $s.Current = ("$(Get-Reg $cfg 'CDNBaseUrl') $(Get-Reg $cfg 'UpdateChannel')" -match '492350f6-3a01-4f97-b9c0-c7c6ddf67d60')
    foreach ($id in $ids) {
        $e = @($all | Where-Object { $_.Key -like "$id - *" })
        $s.Languages += @($e | ForEach-Object { ($_.Key -split ' - ')[-1] })
        $name = @($e | ForEach-Object { $_.Name } | Where-Object { $_ } | Select-Object -Unique) -join ' + '
        if (-not $name) { $name = "Office product $id" }
        $s.Items += New-OfficeItem 'C2R' $id $name $s.Bits $e
    }
    foreach ($p in $all) {
        $n = $p.Name; if (-not $n) { $n = $p.Key }
        if ($p.Uninstall -match 'Office 15.*OfficeClickToRun\.exe') { $s.Items += New-OfficeItem 'OLD' $p.Key $n $p.Bits $p }
        elseif ($p.Uninstall -match 'Office Setup Controller' -and -not $p.Hidden) { $s.Items += New-OfficeItem 'MSI' $p.Key $n $p.Bits $p }
        elseif (-not $p.Hidden -and $p.Key -match '^\{\w\w(\d\d)\w{4}-(\w{4})-\w{4}-([01])\w{3}-\w000000FF1CE\}$') {
            $major = $Matches[1]; $sku = $Matches[2]; $is32 = ($Matches[3] -eq '0')
            if (($is32 -and $sku -match '^(003F|0020|00D1|00AF)$') -or ($major -eq '16' -and $sku -notmatch '^(0060|008C|008F|007E|00FC|00DD)$')) { $s.Items += New-OfficeItem 'PART' $p.Key $n $p.Bits $p }
        }
    }
    try {
        foreach ($a in @(Get-AppxPackage -AllUsers -Name 'Microsoft.Office.Desktop' -ErrorAction Stop)) { $s.Items += New-OfficeItem 'STORE' $a.PackageFullName 'Office from the Microsoft Store' 0 $a }
    }
    catch { Add-LogLine "  Store apps could not be listed: $($_.Exception.Message)" }
    if (-not $ids.Count) {
        if ("$(Get-Reg $script:C2R 'LastScenarioResult')" -eq 'Failure') { $s.Remains += 'a failed installation' }
        if (Test-EngineWaits) { $s.Remains += 'an installation that hangs because it waits for the internet' }
        elseif ((Get-Reg $script:C2R 'ExecutingScenario') -or (Get-Reg "$script:C2R\ProductReleaseIDs" 'WorkingConfiguration')) { $s.Remains += 'an installation that never finished' }
        if (Test-Path -LiteralPath "$env:ProgramFiles\Microsoft Office\root") { $s.Remains += 'program files without a product' }
        if (Get-Reg 'HKLM:\SYSTEM\CurrentControlSet\Services\ClickToRunSvc' 'ImagePath') { $s.Remains += 'an Office service without a product' }
    }
    return $s
}

function Get-OfficePlan($State) {
    # Sorts what is installed: what must go before Office Home 2024 fits, and what can stay.
    # (A complete Office Home 2024 never gets here. An incomplete one must go, because setup.exe would not repair it.)
    $must = @(); $stay = @()
    foreach ($i in $State.Items) {
        if ($i.Id -eq $script:Product) { $i.Name += ' (not complete)' }
        $ok = $false
        if ($i.Kind -eq 'C2R') {
            # Separately bought apps can stay if they are 64-bit, English and on the same update channel.
            $ok = ($i.Id -match '^(Word|Excel|PowerPoint|Outlook|Access|Publisher|Visio|Project|Skype)' -and $i.Bits -eq 64 -and $State.Current -and -not @($State.Languages | Where-Object { $_ -notmatch '^(en-us|x-none)$' }).Count)
        }
        elseif ($i.Kind -eq 'MSI') { $ok = ($i.Bits -eq 64 -and "$($i.Entry.Version)" -match '^(12|14|15)\.') }
        if ($ok) { $stay += $i } else { $must += $i }
    }
    return @{ Must = $must; Stay = $stay }
}

function Confirm-Removal($Plan) {
    # Asks once, before anything is downloaded. The removal itself happens later, when all files are ready.
    if ($Plan.Stay.Count) { Write-Status INFO "These can stay installed next to ${script:Title}: $(@($Plan.Stay | ForEach-Object { $_.Name }) -join '; ')" }
    if (-not $Plan.Must.Count) { return }
    Write-Status WARN "This Office software is in the way. $script:Title cannot be installed next to it:"
    foreach ($i in $Plan.Must) {
        $b = ''; if ($i.Bits) { $b = ", $($i.Bits)-bit" }
        Write-Status INFO "  -  $($i.Name)$b"
    }
    if ($CheckOnly) { return }
    Write-Status INFO 'If you say yes, the script removes it later, after all new files are downloaded and checked. Only programs are removed, not your documents.'
    if (@($Plan.Must | Where-Object { $_.Id -ne $script:Product }).Count) {
        Write-Status INFO "Good to know: $script:Title has Word, Excel, PowerPoint and OneNote. It has NO Outlook, Access or Publisher."
        Write-Status INFO 'If you may want the old Office back one day, write down its product key or Microsoft account first.'
    }
    if (-not (Confirm-Yes 'May the script remove the Office software listed above?')) {
        Stop-Script -Id 'OLD-OFFICE-KEPT' -Code 2 -Problem "You chose to keep the Office software you have. Nothing was changed. $script:Title cannot be installed next to it." -Fix @(
            'If you change your mind, run this script again and answer Y.',
            'Or remove only what you do not need yourself: Settings > Apps > Installed apps. Restart the PC, then run this script again.')
    }
}

function Confirm-Clearing($State, $Plan) {
    # Remains of an installation that failed, for example of the web installer. A new installation would take over
    # their settings and then look for its files on the internet, and wait for them, instead of using the saved files.
    if (-not $State.Remains.Count) { return }
    Write-Status WARN "An earlier Office installation was not finished and left parts on this PC ($($State.Remains -join ', ')). They can make the new installation fail or hang."
    if ($CheckOnly) { Write-Status INFO 'The script offers to clear them away when you run it without -CheckOnly.'; return }
    if (-not (Clear-OfficeRemains $Plan)) { Write-Status WARN 'The script continues without clearing them away.' }
}

function Start-Uninstaller($Item) {
    # Opens the uninstaller that belongs to the product (the same one that Settings > Apps uses).
    $e = @($Item.Entry)[0]
    $exe = ''; $arg = ''
    if ($Item.Kind -eq 'PART') { $exe = "$script:Sys32\msiexec.exe"; $arg = "/x $($e.Key) /qb /norestart" }
    elseif ("$($e.Uninstall)" -match '^\s*"([^"]+)"\s*(.*)$' -or "$($e.Uninstall)" -match '^\s*(.+?\.exe)\s*(.*)$') { $exe = $Matches[1]; $arg = $Matches[2] }
    if (-not $exe -or -not (Test-Path -LiteralPath $exe)) { Add-LogLine "  no uninstaller found for $($Item.Name)"; return }
    Write-Status INFO "Microsoft's uninstaller for '$($Item.Name)' opens in its own window. Please follow it to the end. If it offers a restart, choose No for now."
    try {
        $o = @{ FilePath = $exe; PassThru = $true }
        if ($arg) { $o.ArgumentList = $arg }
        $p = Start-Process @o
        try { $null = $p.Handle } catch { Write-Verbose 'the result will not be known' }
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while (-not $p.WaitForExit(2000)) { Write-Live ('       Waiting for the uninstaller ({0:N0} minutes)' -f $clock.Elapsed.TotalMinutes); if ($script:Awake) { Set-KeepAwake $true } }
        Add-LogLine "  uninstaller ended with code $($p.ExitCode)"
    }
    catch { Add-LogLine "  uninstaller: $((Get-RootError $_.Exception).Message)" }
    Wait-OtherInstallers
}

function Get-StillThere($Plan, [string]$Kind = '.') {
    # Which of the products that should be gone are still installed? Gives Windows 30 seconds to catch up.
    for ($i = 1; $i -le 10; $i++) {
        if (@(Get-BusyInstallers).Count) { Wait-OtherInstallers; $i = 1 }
        $now = Get-OfficeState
        $left = @($now.Items | Where-Object { $x = $_; $x.Kind -match $Kind -and @($Plan.Must | Where-Object { $_.Kind -eq $x.Kind -and $_.Id -eq $x.Id }).Count })
        if (-not $left.Count) { return }
        if ($i -lt 10) { Write-Live '       Checking that it is gone...'; Start-Sleep -Seconds 3 }
    }
    Clear-Live
    return $left
}

function Remove-OldOffice($Plan) {
    # Only called after you said yes. Uses Microsoft's own tools and checks the result after each one.
    $modern = @($Plan.Must | Where-Object { $_.Kind -eq 'C2R' })
    if ($modern.Count) {
        Write-Status INFO "Removing with Microsoft's setup.exe: $(@($modern | ForEach-Object { $_.Name }) -join '; ')"
        try { Start-Service ClickToRunSvc -ErrorAction Stop } catch { Add-LogLine "  Office service: $($_.Exception.Message)" }
        $all = -not @($Plan.Stay | Where-Object { $_.Kind -eq 'C2R' }).Count
        $xml = Write-SetupXml -Kind remove -Products @($modern | ForEach-Object { $_.Id }) -All $all
        $null = Invoke-Setup -Mode configure -Xml $xml -Label 'Removing old Office'
        $left = @(Get-StillThere $Plan 'C2R')
        if ($left.Count) { Write-Status WARN 'That did not remove everything. Trying the uninstaller that belongs to the product.' }
        foreach ($i in $left) { Start-Uninstaller $i }
    }
    foreach ($i in @($Plan.Must | Where-Object { $_.Kind -in 'MSI', 'OLD', 'PART' })) { Start-Uninstaller $i }
    foreach ($i in @($Plan.Must | Where-Object { $_.Kind -eq 'STORE' })) {
        Write-Status INFO 'Removing Office from the Microsoft Store'
        try { Remove-AppxPackage -Package $i.Id -AllUsers -ErrorAction Stop } catch { Add-LogLine "  Store app: $($_.Exception.Message)" }
    }
    $left = @(Get-StillThere $Plan)
    if (@($left | Where-Object { $_.Kind -eq 'C2R' }).Count) {
        Write-Status WARN "Microsoft's uninstallers could not remove: $(@($left | ForEach-Object { $_.Name }) -join '; ')"
        $null = Clear-OfficeRemains $Plan
        $left = @(Get-StillThere $Plan)
    }
    if ($left.Count) {
        Stop-Script -Id 'REMOVE-FAILED' -Problem "This old Office software is still installed: $(@($left | ForEach-Object { $_.Name }) -join '; ')." -Fix @(
            'Restart the PC (Start > Power > Restart).',
            'Open Settings > Apps > Installed apps, find the product, click the three dots and choose Uninstall.',
            'If that fails: open the Start menu, type "Get Help", open it, type "uninstall Office" and follow Microsoft''s uninstall helper.',
            'Restart again and run this script again. The downloaded files are kept.')
    }
    Write-Status OK 'The old Office software is removed'
    $r = Get-PendingRestart
    if ($r.Strong) { Request-Restart "Windows wants to finish the removal with a restart ($($r.Strong -join ', '))." }
}

function Clear-OfficeRemains($Plan) {
    # Removes what a failed Click-to-Run Office left behind, following Microsoft's own article "Manually
    # uninstall Office". More careful than the article: it asks first, keeps a copy of the registry settings,
    # deletes only the installer's own folders inside "Microsoft Office", and never runs while a product
    # that should stay (such as Visio) uses the same files. Returns $true when done.
    $state = Get-OfficeState
    $mayGo = @($script:Product) + @($Plan.Must | ForEach-Object { $_.Id })
    $others = @($state.Items | Where-Object { $_.Kind -eq 'C2R' -and $mayGo -notcontains $_.Id })
    if ($others.Count) { Write-Status WARN "The damaged parts cannot be cleared, because that would also break: $(@($others | ForEach-Object { $_.Name }) -join '; ')"; return $false }
    $msi = @($state.Items | Where-Object { $_.Kind -eq 'MSI' }).Count -gt 0
    Write-Status INFO 'The script can clear away these unfinished or damaged Office parts (program files, service, tasks and settings of the Office installer), following Microsoft''s published steps. Your documents stay. A copy of the settings is kept in the Logs folder.'
    if (-not (Confirm-Yes 'Shall the script clear away the unfinished or damaged Office parts?')) { return $false }
    $copy = Join-Path ([IO.Path]::GetDirectoryName($script:Log)) ('Office settings before clean-up {0}.reg' -f (Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv))
    if (Test-Path -LiteralPath $script:C2R) {
        $r = Invoke-Tool "$script:Sys32\reg.exe" ('export "HKLM\SOFTWARE\Microsoft\Office\ClickToRun" "{0}" /y' -f $copy) 60
        if ($r.Code -ne 0) { Write-Status WARN 'The settings could not be saved first, so nothing was cleared.'; return $false }
    }
    foreach ($t in 'Office Automatic Updates 2.0', 'Office Automatic Updates', 'Office Subscription Maintenance', 'Office ClickToRun Service Monitor', 'OfficeTelemetryAgentLogOn2016', 'OfficeTelemetryAgentFallBack2016', 'Office Feature Updates', 'Office Feature Updates Logon') {
        $null = Invoke-Tool "$script:Sys32\schtasks.exe" "/delete /tn `"\Microsoft\Office\$t`" /f" 30
    }
    $null = Invoke-Tool "$script:Sys32\sc.exe" 'config ClickToRunSvc start= disabled' 30       # so that Windows does not start it again
    $null = Invoke-Tool "$script:Sys32\sc.exe" 'stop ClickToRunSvc' 30
    foreach ($p in @(Get-Process -Name OfficeClickToRun, OfficeC2RClient, AppVShNotify -ErrorAction SilentlyContinue)) { Stop-Tree $p.Id }
    foreach ($b in @(Get-BusyInstallers | Where-Object { $_.Setup })) { Stop-Tree $b.Id }
    $null = Invoke-Tool "$script:Sys32\sc.exe" 'delete ClickToRunSvc' 30
    Start-Sleep -Seconds 2
    $paths = @()
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not $pf) { continue }
        foreach ($n in 'root', 'Updates', 'PackageManifests', 'AppXManifest.xml', 'FileSystemMetadata.xml') { $paths += "$pf\Microsoft Office\$n" }
        if (-not $msi) { $paths += "$pf\Microsoft Office\Office16" }                     # an older type of Office 2016 would use it too
        $paths += "$pf\Microsoft Office 16"
    }
    $paths += "$env:CommonProgramFiles\Microsoft Shared\ClickToRun", "$env:ProgramData\Microsoft\ClickToRun", "$env:ProgramData\Microsoft\Office\ClickToRunPackagerLocker", "$env:ProgramData\Microsoft\Office\ClickToRunPackageLocker"
    $stuck = @()
    foreach ($p in $paths) { if (Test-Path -LiteralPath $p) { Write-Live "       Clearing $p"; if (-not (Remove-Path $p)) { $stuck += $p } } }
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ($pf -and (Test-Path -LiteralPath "$pf\Microsoft Office") -and -not @(Get-ChildItem -LiteralPath "$pf\Microsoft Office" -Force -ErrorAction SilentlyContinue).Count) { $null = Remove-Path "$pf\Microsoft Office" }
    }
    if (Get-Reg 'HKLM:\SYSTEM\CurrentControlSet\Services\ClickToRunSvc' 'ImagePath') { $stuck += 'the Office service' }      # Windows deletes it at the next start
    $keys = @($script:C2R, 'HKLM:\SOFTWARE\Microsoft\AppVISV')
    $keys += @(Get-InstalledPrograms | Where-Object { $_.Uninstall -match 'ClickToRun\\OfficeClickToRun\.exe' -and $_.Uninstall -notmatch 'Office 15' } | ForEach-Object { $_.Path })
    foreach ($k in $keys) {
        try { if (Test-Path -LiteralPath $k) { Remove-Item -LiteralPath $k -Recurse -Force -ErrorAction Stop } } catch { Add-LogLine "  key $k : $($_.Exception.Message)"; $stuck += $k }
    }
    foreach ($g in '{90160000-008F-0000-1000-0000000FF1CE}', '{90160000-008C-0000-0000-0000000FF1CE}', '{90160000-008C-0409-0000-0000000FF1CE}', '{90160000-007E-0000-1000-0000000FF1CE}', '{90160000-008C-0000-1000-0000000FF1CE}', '{90160000-008C-0409-1000-0000000FF1CE}') {
        if (@(Get-InstalledPrograms | Where-Object { $_.Key -eq $g }).Count) { $null = Invoke-Tool "$script:Sys32\msiexec.exe" "/x $g /qn /norestart" 300 }
    }
    Clear-Live
    if ($stuck.Count) {
        Add-LogLine "  still there: $($stuck -join '; ')"
        Stop-Script -Id 'CLEANUP-LOCKED' -Code 3 -Problem 'Some of these Office parts are still in use, so they could not be cleared yet.' -Fix @('Click Start > Power > Restart (not "Shut down").', 'Run this script again. The downloaded files are kept.')
    }
    Write-Status OK 'The unfinished or damaged Office parts are cleared away'
    return $true
}

# ==================================================================================================
#  Microsoft's setup.exe (Office Deployment Tool)
# ==================================================================================================
function Get-SetupExe {
    # Puts a verified copy of Microsoft's setup.exe into the working folder: from the Download Center,
    # else from Microsoft's Office server, else an earlier copy on this PC or the USB drive.
    $exe = Join-Path $script:Work 'setup.exe'
    $why = @()
    if ($script:Net.Http -or $script:Net.Https) {
        Write-Status INFO 'Getting the current Office Deployment Tool from Microsoft'
        $page = Get-Web $script:OdtPage
        if ($page.Ok -and ([Text.Encoding]::UTF8.GetString($page.Bytes) -replace '\\/', '/') -match 'https://download\.microsoft\.com/download/[\w/.-]+/officedeploymenttool_[\d_-]+\.exe') {
            $pack = Join-Path $script:Work 'officedeploymenttool.exe'
            $w = Get-Web $Matches[0] -TimeoutSec 60
            if ($w.Ok) {
                [IO.File]::WriteAllBytes($pack, $w.Bytes)
                $s = Test-MicrosoftFile $pack
                if ($s.Ok) {
                    $out = Join-Path $script:Work 'odt'
                    $null = Remove-Path $out
                    $null = Invoke-Tool $pack ('/extract:"{0}" /quiet' -f $out) 120
                    $new = Join-Path $out 'setup.exe'
                    if (Test-Path -LiteralPath $new) { try { [IO.File]::Copy($new, $exe, $true) } catch { $why += "the unpacked setup.exe could not be copied: $((Get-RootError $_.Exception).Message)" } } else { $why += 'the Download Center package could not be unpacked' }
                }
                else { $why += "the Download Center package was refused because $($s.Why)" }
            }
            else { $why += "Download Center: $($w.Why)" }
        }
        else { $why += "Download Center page: $($page.Why)" }
        if (-not (Test-SetupExe $exe).Ok) {
            foreach ($url in $script:OdtDirect, ($script:OdtDirect -replace '^https', 'http')) {
                $w = Get-Web $url -TimeoutSec 60
                if (-not $w.Ok) { $why += "Office server: $($w.Why)"; continue }
                try { [IO.File]::WriteAllBytes($exe, $w.Bytes) } catch { $why += "setup.exe could not be saved: $((Get-RootError $_.Exception).Message)"; continue }
                $s = Test-SetupExe $exe
                if ($s.Ok) { break }
                $why += "the file from the Office server was refused because $($s.Why)"
            }
        }
    }
    if (-not (Test-SetupExe $exe).Ok) {
        foreach ($dir in $script:Source, $PSScriptRoot, $script:Base) {
            if (-not $dir) { continue }
            $old = Join-Path $dir 'setup.exe'
            if (-not (Test-Path -LiteralPath $old)) { continue }
            $s = Test-SetupExe $old
            if ($s.Ok) { [IO.File]::Copy($old, $exe, $true); Add-LogLine "  using the copy $old"; break }
            $why += "$old was refused because $($s.Why)"
        }
    }
    $s = Test-SetupExe $exe
    if (-not $s.Ok) {
        if (-not $why.Count) { $why += $s.Why }
        Stop-Script -Id 'SETUP-EXE' -Problem "Microsoft's setup.exe could not be obtained with a valid Microsoft signature ($(@($why | Select-Object -Unique) -join '; '))." -Fix @(
            'Open https://www.microsoft.com/download/details.aspx?id=49117 in a browser and download the Office Deployment Tool.',
            "Double-click the downloaded file, accept, and choose the folder $script:Base",
            'Run this script again. It uses that copy after checking its signature.')
    }
    $v = [Diagnostics.FileVersionInfo]::GetVersionInfo($exe)
    Write-Status OK "setup.exe $($v.FileVersion) is signed by Microsoft Corporation"
    Add-LogLine "  signer: $($s.Signer) | root: $($s.Root)"
}

function Write-SetupXml {
    # Writes the instructions for setup.exe. AcceptEULA accepts Microsoft's license terms, as clicking
    # through the normal installer does. No product key is used.
    param([ValidateSet('download', 'install', 'remove')][string]$Kind, [string]$Version = '', [string[]]$Products = @(), [bool]$All = $false, [string]$To = $script:Source)
    $x = @('<Configuration>')
    if ($Kind -eq 'remove') {
        if ($All) { $x += '  <Remove All="TRUE" />' }
        else { $x += '  <Remove>'; foreach ($p in $Products) { $x += "    <Product ID=`"$([Security.SecurityElement]::Escape($p))`" />" }; $x += '  </Remove>' }
    }
    else {
        $v = ''; if ($Version) { $v = " Version=`"$Version`"" }
        $x += "  <Add SourcePath=`"$([Security.SecurityElement]::Escape($To))`" OfficeClientEdition=`"64`" Channel=`"Current`"$v>"
        $x += "    <Product ID=`"$script:Product`">", '      <Language ID="en-us" />', '    </Product>', '  </Add>'
    }
    $x += '  <Display Level="None" AcceptEULA="TRUE" />', '</Configuration>'
    $file = Join-Path $script:Work "$Kind.xml"
    [IO.File]::WriteAllText($file, ($x -join "`r`n"), (New-Object Text.UTF8Encoding $false))
    Add-LogLine "  $Kind.xml: $(($x -join ' ') -replace '\s+', ' ')"
    return $file
}

function Stop-Tree([int]$Id) {
    # Ends a program together with its child programs: with the Windows tool for that, otherwise one by one.
    $main = Get-Process -Id $Id -ErrorAction SilentlyContinue
    $since = $null
    try { if ($main) { $since = $main.StartTime } } catch { Write-Verbose 'start time unknown' }
    $done = Invoke-Tool "$script:Sys32\taskkill.exe" "/PID $Id /T /F" 30
    if (-not $main -or $done.Code -eq 0) { return }
    $ids = @($Id)
    if ($since) {
        try {
            # Windows uses the numbers of ended programs again, so only programs that started later can be its children.
            $later = @(Get-CimInstance Win32_Process -OperationTimeoutSec 20 | Where-Object { $_.CreationDate -ge $since })
            for ($i = 0; $i -lt $ids.Count; $i++) {
                foreach ($c in $later) { if ([int]$c.ParentProcessId -eq $ids[$i] -and $ids -notcontains [int]$c.ProcessId) { $ids += [int]$c.ProcessId } }
            }
        }
        catch { Add-LogLine "  child programs are not known: $($_.Exception.Message)" }
    }
    foreach ($n in $ids) { Stop-Process -Id $n -Force -ErrorAction SilentlyContinue }
}

function Get-NewBytes([hashtable]$Last) {
    # Bytes that arrived since the last call on the busiest network adapter, or nothing when unknown.
    # Adapters are not added up, because a virtual adapter repeats the traffic of a real one.
    try {
        $most = [long]0
        foreach ($n in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            if ("$($n.OperationalStatus)" -ne 'Up' -or "$($n.NetworkInterfaceType)" -match 'Loopback|Tunnel') { continue }
            $b = [long]$n.GetIPStatistics().BytesReceived
            if ($Last.ContainsKey($n.Id) -and $b - $Last[$n.Id] -gt $most) { $most = $b - $Last[$n.Id] }
            $Last[$n.Id] = $b
        }
        return $most
    }
    catch { return $null }
}

function Get-SetupLogMarks {
    # Size and time of every log that Microsoft's installer has written so far.
    $marks = @{}
    foreach ($d in (@($env:TEMP, "$env:SystemRoot\Temp") | Select-Object -Unique)) {
        foreach ($f in @(Get-ChildItem -LiteralPath $d -Filter '*.log' -File -ErrorAction SilentlyContinue)) {
            if ($f.Name -match '-\d{8}-\d{4}[a-z]*\.log$') { $marks[$f.FullName] = "$($f.Length) $($f.LastWriteTimeUtc.Ticks)" }
        }
    }
    return $marks
}

function Find-SetupLogs([hashtable]$Before) {
    # The logs that Microsoft's installer started or continued since the marks $Before were taken, newest last. They are
    # compared, because the time alone misleads: after a corrected clock, an old log can have a time in the future.
    $now = Get-SetupLogMarks
    return @($now.Keys | Where-Object { $now[$_] -ne $Before[$_] } | ForEach-Object { Get-Item -LiteralPath $_ -ErrorAction SilentlyContinue } | Sort-Object LastWriteTime)
}

function Read-SharedText([string]$Path, [int]$LastKB = 0) {
    # Reads a text file that another program may still be writing to.
    $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]'ReadWrite, Delete'))
    try {
        $two = New-Object byte[] 2
        $null = $fs.Read($two, 0, 2)
        $enc = [Text.Encoding]::UTF8
        if ($two[1] -eq 0 -or ($two[0] -eq 255 -and $two[1] -eq 254)) { $enc = [Text.Encoding]::Unicode }
        $from = [long]0
        if ($LastKB -gt 0 -and $fs.Length -gt $LastKB * 1KB) { $from = $fs.Length - $LastKB * 1KB; $from -= $from % 2 }
        $null = $fs.Seek($from, [IO.SeekOrigin]::Begin)
        return (New-Object IO.StreamReader($fs, $enc)).ReadToEnd()
    }
    finally { $fs.Dispose() }
}

function Get-EngineProgress([hashtable]$Before) {
    # Progress (0-100) that the Office installer notes in its log, or -1 when unknown.
    foreach ($f in @(Find-SetupLogs $Before | Sort-Object LastWriteTime -Descending)) {
        try {
            $m = [regex]::Matches((Read-SharedText $f.FullName 400), 'total progress is now (\d+)')
            if ($m.Count) { return [int]$m[$m.Count - 1].Groups[1].Value }
        }
        catch { Write-Verbose 'log is busy' }
    }
    return -1
}

function Get-SetupDigest([hashtable]$Before) {
    # Copies Microsoft's logs next to the script's log and picks out what explains a failure.
    $d = New-Object psobject -Property @{ Header = ''; Body = ''; Shown = ''; Errors = @(); Numbers = @(); Check = ''; Countries = $null }
    $where = @{ GeoName = ''; EcsCountryCode = '' }
    $dir = Join-Path ([IO.Path]::GetDirectoryName($script:Log)) 'Microsoft setup logs'
    $seen = [ordered]@{}
    foreach ($f in @(Find-SetupLogs $Before)) {
        try {
            New-Folder $dir
            [IO.File]::Copy($f.FullName, (Join-Path $dir ($f.Name -replace ('(?i)^' + [regex]::Escape("$env:COMPUTERNAME")), 'PC')), $true)
        }
        catch { Add-LogLine "  could not copy $($f.Name)" }
        try {
            $t = Read-SharedText $f.FullName
            $m = [regex]::Matches($t, 'Showing Failure Dialog[^\r\n]*?\\"Header\\":\\"(.*?)\\",\\"Body\\":\\"(.*?)\\"[,}]([^\r\n]*)')
            if ($m.Count) {
                $x = $m[$m.Count - 1]
                $d.Header = $x.Groups[1].Value; $d.Body = ($x.Groups[2].Value -replace '\\+[nr]', ' ' -replace '\s+', ' ')
                if ($x.Groups[3].Value -match '\\"ErrorCode\\":\\"([^\\"]+)') { $d.Shown = $Matches[1] }
            }
            foreach ($m in [regex]::Matches($t, '"Data\.PreReqResult": "[1-9]\d*:(\w+)"')) { $d.Check = $m.Groups[1].Value }      # which of its own checks failed
            foreach ($m in [regex]::Matches($t, '"Data\.BlockedRegions": "([A-Za-z ,;]*)"')) { $d.Countries = @($m.Groups[1].Value -split '[ ,;]+' | Where-Object { $_ }) }
            foreach ($m in [regex]::Matches($t, '"Data\.(GeoName|EcsCountryCode)": "(\w*)"')) { $where[$m.Groups[1].Value] = $m.Groups[2].Value }
            foreach ($m in [regex]::Matches($t, '\tUnexpected\t([^\r\n]*?)"ErrorCode": (-?\d+), "ErrorType": "([^"]*)"[^\r\n]*?"ErrorMessage": "((?:[^"\\]|\\.)*)"')) {
                if ($m.Groups[2].Value -eq '0' -or $m.Value -match 'd640\.cab|InspectorTool|Centennial') { continue }      # normal noise
                $msg = $m.Groups[4].Value -replace '\\+([nr])', ' ' -replace '\\', ''; if ($msg.Length -gt 170) { $msg = $msg.Substring(0, 170) }
                $key = "$($m.Groups[2].Value) $($m.Groups[3].Value) $msg".Trim()
                if ($seen.Contains($key)) { $seen[$key]++ } else { $seen[$key] = 1 }
                $codes = @([long]$m.Groups[2].Value)
                if ($msg -match '0x([0-9a-fA-F]{1,8})\b') { $codes += [Convert]::ToInt64($Matches[1], 16) }
                foreach ($v in $codes) {
                    if ($v -lt 0) { $v += 4294967296 }
                    if ($v -ge 2147942400 -and $v -le 2148007935) { $v = $v -band 65535 }            # 0x8007xxxx carries a Windows error number
                    $d.Numbers += "$v"
                }
            }
        }
        catch { Add-LogLine "  could not read $($f.Name): $($_.Exception.Message)" }
    }
    $d.Errors = @($seen.Keys | ForEach-Object { "$_  (x$($seen[$_]))" } | Select-Object -Last 12)
    $d.Numbers = @($d.Numbers | Select-Object -Unique)
    if ($d.Body) { Add-LogLine "  Microsoft's installer said: $($d.Header) | $($d.Body) | code $($d.Shown)" }
    if ($d.Check) { Add-LogLine "  Microsoft's installer refused: check '$($d.Check)' (country in Windows '$($where.GeoName)', seen by Microsoft's server '$($where.EcsCountryCode)', not allowed: $($d.Countries -join ', '))" }
    foreach ($e in $d.Errors) { Add-LogLine "  Microsoft's log: $e" }
    return $d
}

function Invoke-Setup {
    # Runs setup.exe, shows progress and notices when it hangs. Result: Code and how it Ended
    # (exit = by itself, stalled = no progress and stopped, finished = done but still open, waiting = the installer
    # waits for the internet, left = you stopped waiting, region = it will refuse because of the country,
    # answered = Microsoft's server said in which country this PC is). Mode "ask" only waits for that answer.
    param([ValidateSet('download', 'configure', 'ask')][string]$Mode, [string]$Xml, [string]$Label)
    $exe = Join-Path $script:Work 'setup.exe'
    $r = New-Object psobject -Property @{ Code = $null; Ended = ''; Digest = $null }
    $w = @{ Logs = Get-SetupLogMarks; Start = Get-Minutes; Mark = Get-Minutes; Net = [long]0; Last = @{}; NetMark = [long]0; Size = -1; Cpu = 0; Tick = 0; Seen = $false; Done = $null; Pct = -1; Naps = 0; Noted = 0; Have = 0; Dir = '' }
    if ($Mode -eq 'download') {
        $w.Dir = Join-Path $script:Source "Office\Data\$($script:Net.Latest)"
        $w.Have = Get-FolderMB $w.Dir
        $null = Get-NewBytes $w.Last
    }
    $p = $null; $guard = $null; $began = $false
    try {
        # The file stays open while it runs, so that nobody can swap it between the check and the start.
        $guard = New-Object IO.FileStream($exe, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        $sig = Test-SetupExe $exe
        if (-not $sig.Ok) { Stop-Script -Id 'SETUP-SIGNATURE' -Problem "setup.exe was not started because $($sig.Why)." -Fix @('Run this script again to get a fresh copy. If this repeats, scan the PC with Windows Security.') }
        $p = New-Object Diagnostics.Process
        $p.StartInfo.FileName = $exe
        $verb = $Mode; if ($Mode -eq 'ask') { $verb = 'download' }
        $p.StartInfo.Arguments = '/{0} "{1}"' -f $verb, $Xml
        $p.StartInfo.WorkingDirectory = $script:Work
        $p.StartInfo.UseShellExecute = $false
        $p.StartInfo.CreateNoWindow = $true
        Add-LogLine "  start: setup.exe $($p.StartInfo.Arguments)"
        $null = $p.Start()
        $began = $true
        while (-not $p.WaitForExit(2000)) {
            if ($script:Awake) { Set-KeepAwake $true }
            $w.Tick++
            try { $r.Ended = switch ($Mode) { 'download' { Watch-Download $w $Label } 'ask' { Watch-Answer $w } default { Watch-Engine $w $Label } } }
            catch { $r.Ended = ''; if ($w.Tick % 30 -eq 1) { Add-LogLine "  progress is not available: $($_.Exception.Message)" } }      # never a reason to stop
            if ($r.Ended) { break }
        }
        if (-not $r.Ended) { $r.Ended = 'exit'; $r.Code = $p.ExitCode }
    }
    catch {
        if ($began -or $_.Exception.Data.Contains('Id')) { throw }
        $e = Get-RootError $_.Exception
        Stop-Script -Id 'SETUP-START' -Problem "Microsoft's setup.exe could not be started: $($e.Message)" -Fix @('If a security program shows a warning, allow the file (its Microsoft signature was checked).', 'Restart the PC and run this script again.',
            'If it still does not start, Windows itself may be damaged: click Start, type cmd, click "Run as administrator", type  sfc /scannow  and press Enter. When it is finished, restart the PC and run this script again.')
    }
    finally {
        if ($p) {
            $running = $false
            try { $running = -not $p.HasExited } catch { $running = $false }
            if ($running -and ($Mode -ne 'configure' -or $r.Ended -eq 'finished')) { Stop-Tree $p.Id }      # an installation is never cut off
            $p.Dispose()
        }
        if ($guard) { $guard.Dispose() }
    }
    Clear-Live
    Add-LogLine ('  setup.exe /{0} ended: {1}, code {2}, after {3:N1} minutes' -f $Mode, $r.Ended, $r.Code, ((Get-Minutes) - $w.Start))
    $r.Digest = Get-SetupDigest $w.Logs
    if ($null -ne $r.Digest.Countries) { $script:NoGo = @($r.Digest.Countries) }
    return $r
}

function Watch-Answer($w) {
    # Mode "ask": ends setup.exe a few seconds after Microsoft's server answered, or after a minute without an answer.
    Write-Live "       Waiting for the answer of Microsoft's server..."
    if (Get-Reg "$script:Ecs\officeclicktorun" 'Expires') { $w.Naps++; if ($w.Naps -ge 3) { return 'answered' } }
    if ((Get-Minutes) - $w.Start -ge 1) { return 'stalled' }
    return ''
}

function Update-ServerCountry {
    # Lets setup.exe ask Microsoft's server again in which country this PC is. For that, only the stored answer is
    # deleted. The country noted from it stays, so setup.exe goes on refusing until the server itself names another
    # one. The script never enters a country. Returns $true when the server answered.
    $xml = Write-SetupXml -Kind download -To (Join-Path $script:Work 'ask')
    $key = "$script:Ecs\officeclicktorun"
    for ($i = 1; $i -le 2; $i++) {
        try { if (Test-Path -LiteralPath $key) { Remove-Item -LiteralPath $key -Recurse -Force -ErrorAction Stop } } catch { Add-LogLine "  key $key : $($_.Exception.Message)" }
        $null = Invoke-Setup -Mode ask -Xml $xml -Label 'Asking'
        $null = Remove-Path (Join-Path $script:Work 'ask')
        if (Get-Reg $key 'Expires') { Add-LogLine "  Microsoft's server sees this PC in '$((Get-Region).Server)'"; return $true }
    }
    Add-LogLine "  Microsoft's server gave no answer"
    return $false
}

function Resolve-Region {
    # Called when setup.exe refuses, or is going to refuse, because of the country. Comes back when the reason is gone,
    # for example because a VPN is off. Otherwise the script stops here, before anything was removed or installed.
    $null = Resolve-Problem {
        $g = Get-Region
        if ($g.BadWindows) {
            $c = Get-CountryName $g.Windows
            return @{ Id = 'REGION-BLOCKED'; Fix = (Get-RegionFix $c 'windows'); Problem = "In Windows, $c is set as the country of this PC. Microsoft's installer refuses to work there." }
        }
        if (-not $g.BadServer) { return }
        $c = Get-CountryName $g.Server
        Write-Status INFO "Microsoft's installer has noted that this PC is in $c. It asks Microsoft's server again now (up to 2 minutes)."
        $new = Update-ServerCountry
        $g = Get-Region
        if (-not $g.BadServer) { Write-Status OK "Microsoft's server now sees this PC in $(Get-CountryName $g.Server). The installer has no objection"; return }
        $c = Get-CountryName $g.Server
        if ($new) { @{ Id = 'REGION-BLOCKED'; Fix = (Get-RegionFix $c 'server'); Problem = "Microsoft's server sees this PC in $c, because of its internet address. Microsoft's installer refuses to work there." } }
        else {
            @{ Id = 'REGION-BLOCKED'; Fix = @('Connect this PC to the internet, with VPN and proxy programs switched off.') + @(Get-RegionFix $c 'server' | Select-Object -Skip 1)
                Problem = "Microsoft's installer has noted that this PC is in $c and refuses to work there. Microsoft's server (ecs.office.com) could not be asked again." }
        }
    }
}

function Watch-Download($w, [string]$Label) {
    # Shows the progress of a download. Returns 'stalled' after 15 minutes without any sign of life:
    # no new data in the folder, no real network traffic (Windows may collect the data elsewhere first), no work.
    # Returns 'region' when the country is not allowed: setup.exe downloads once, but refuses at its next start.
    if ($w.Tick -ge 3 -and (Get-Region).BadServer) { return 'region' }
    $new = Get-NewBytes $w.Last
    if ($new) { $w.Net += $new }
    $min = (Get-Minutes) - $w.Start
    if ($w.Tick % 5 -eq 1) {
        $size = Get-FolderMB $w.Dir
        $cpu = Get-CpuSeconds 'setup'
        $traffic = $w.Net - $w.NetMark -gt 50e6 -and $w.Net -lt 1.5e6 * $script:FullMB          # more than the usual background traffic
        if ($size -ne $w.Size -or $traffic -or $cpu - $w.Cpu -gt 5) { $w.Mark = Get-Minutes; $w.Size = $size; $w.NetMark = $w.Net; $w.Cpu = $cpu }
    }
    $got = [Math]::Max($w.Net / 1e6, $w.Size - $w.Have)
    $need = [Math]::Max(1, $script:FullMB - $w.Have)
    if ($got -ge $need * 0.995) { Write-Live ('       {0}: almost done, checking files ({1:N0} minutes)' -f $Label, $min) }
    else { Write-Live ('       {0}: about {1:N0} of {2:N0} MB ({3:N0}%), {4:N1} MB per second, {5:N0} minutes' -f $Label, $got, $need, (100 * $got / $need), ($got / [Math]::Max(1, $min * 60)), $min) }
    if ([int][Math]::Floor($min / 5) -gt $w.Noted) { $w.Noted = [int][Math]::Floor($min / 5); Add-LogLine ('  after {0:N0} minutes: {1:N0} MB received, folder {2:N0} MB' -f $min, $got, $w.Size) }
    if ((Get-Minutes) - $w.Mark -ge 15) { return 'stalled' }
    return ''
}

function Get-CpuSeconds([string[]]$Names) {
    $sum = 0
    foreach ($x in @(Get-Process -Name $Names -ErrorAction SilentlyContinue)) { try { $sum += $x.TotalProcessorTime.TotalSeconds } catch { Write-Verbose 'no access' } }
    return $sum
}

function Test-EngineWaits {
    # The Office installer notes the state of its tasks in the registry. "Hibernated" means that a file
    # could not be fetched and that it only tries again every minute.
    if ("$(Get-Reg $script:C2R 'ExecutingScenario')" -ne 'INSTALL') { return $false }
    try {
        $k = Get-Item -LiteralPath "$script:C2R\Scenario\INSTALL\TasksState" -ErrorAction Stop
        foreach ($v in $k.GetValueNames()) { if ($v -like 'STREAM:*' -and "$($k.GetValue($v))" -eq 'TASKSTATE_HIBERNATED') { return $true } }
    }
    catch { Write-Verbose 'no such task' }
    return $false
}

function Watch-Engine($w, [string]$Label) {
    # Shows the progress of an installation or removal and notices when it is done although setup.exe stays open,
    # when it only waits for the internet, and when nothing moves any more.
    $min = (Get-Minutes) - $w.Start
    if ($w.Tick % 30 -eq 1) {          # once a minute: do the Office folders change, does the installer work?
        $size = (Get-FolderMB "$env:ProgramFiles\Microsoft Office") + (Get-FolderMB "$env:ProgramData\Microsoft\ClickToRun")
        $cpu = Get-CpuSeconds 'OfficeClickToRun', 'Integrator', 'msiexec', 'setup'
        if ($size -ne $w.Size -or $cpu - $w.Cpu -gt 30) { $w.Mark = Get-Minutes; $w.Naps = 0; $w.Size = $size; $w.Cpu = $cpu }
        if ($cpu -lt $w.Cpu) { $w.Cpu = $cpu }
    }
    if ($w.Tick % 3 -eq 1) {
        $pct = Get-EngineProgress $w.Logs
        if ($pct -gt $w.Pct) { $w.Pct = $pct; $w.Mark = Get-Minutes; $w.Naps = 0 }
        if (Test-EngineWaits) { $w.Naps++; if ($w.Naps -ge 50) { return 'waiting' } }                # about 5 minutes
        if (Get-Reg $script:C2R 'ExecutingScenario') { $w.Seen = $true; $w.Done = $null }
        elseif ($w.Seen -and (Get-Reg $script:C2R 'LastScenarioResult')) {
            if ($null -eq $w.Done) { $w.Done = Get-Minutes }
            elseif ((Get-Minutes) - $w.Done -ge 4) { return 'finished' }
        }
    }
    $pct = ''; if ($w.Pct -ge 0) { $pct = " $($w.Pct)%," }
    Write-Live ('       {0}:{1} {2:N0} minutes. Please leave the PC on.' -f $Label, $pct, $min)
    if ([int][Math]::Floor($min / 5) -gt $w.Noted) { $w.Noted = [int][Math]::Floor($min / 5); Add-LogLine ('  after {0:N0} minutes: progress {1}' -f $min, $w.Pct) }
    if ((Get-Minutes) - $w.Mark -ge 20) {
        Write-Status WARN 'There was no visible progress for 20 minutes. On a slow PC this can be normal.'
        if (-not (Confirm-Yes 'Keep waiting?')) { return 'left' }
        $w.Mark = Get-Minutes
    }
    return ''
}

# ==================================================================================================
#  Error codes in plain English
# ==================================================================================================
function Get-CodeText($Code) {
    if ($null -eq $Code) { return 'without a code' }
    if ([long]$Code -lt 0) { return ('code {0} = 0x{1:X8}' -f $Code, [int]$Code) }
    return "code $Code"
}

function Get-ErrorHelp($Code, $Digest) {
    # Explains why Microsoft's setup.exe failed. Looks at its exit code, at the message it wanted to
    # show and at serious errors in its log. Meanings and fixes follow Microsoft's support articles.
    $n = 0; if ($null -ne $Code) { $n = [long]$Code }
    $win = -1                                                    # the Windows error number inside the code
    if ($n -lt 0) { $hex = '{0:X8}' -f [int]$n; if ($hex -like '8007*') { $win = [Convert]::ToInt32($hex.Substring(4), 16) } } else { $hex = ''; if ($n -lt 16000) { $win = $n } }
    $say = ''; $log = @()
    if ($Digest) { $say = "$($Digest.Header) $($Digest.Body) $($Digest.Shown)"; $log = @($Digest.Numbers) }
    $free = Get-FreeGB $env:SystemRoot
    $restart = 'Restart the PC (Start > Power > Restart, not "Shut down") and run this script again. The downloaded files are kept.'

    $check = ''; if ($Digest) { $check = "$($Digest.Check)" }                       # the check of setup.exe that failed, if any
    if ($check -match '^Regional') {
        return @{ Id = 'REGION-BLOCKED'; Retry = $false; Meaning = 'Microsoft does not allow this installation in the country where its installer sees this PC'; Fix = @(Get-RegionFix) + 'Then run this script again.' }
    }
    if ($check -match 'MinOs') {
        return @{ Id = 'SETUP-WINDOWS-OLD'; Retry = $false; Meaning = 'this Windows version is too old for the current Office'; Fix = @('Open Settings > Windows Update and install everything.', $restart) }
    }
    if ($check -match 'NewBootstrapper|ClientUpdate') { $n = 17004; $win = -1 }
    if ($check -match 'SxS|MSI|PreRelease|Bitness|64Bit') { $win = 1603 }
    if ($check -eq 'NoDiskSpace') { $win = 112 }
    if ($win -in 112, 39 -or $log -contains '112' -or $say -match 'disk space' -or ($null -ne $free -and $free -lt 1)) {
        return @{ Id = 'SETUP-DISK-FULL'; Retry = $false; Meaning = 'the drive became full during the installation'; Fix = @(Get-DiskFix) + 'Run this script again.' }
    }
    if ($win -in 21, 23, 483, 1117, 1392 -or @($log | Where-Object { $_ -in '23', '483', '1117', '1392' }).Count) {
        return @{ Id = 'SETUP-DISK-ERROR'; Retry = $false; Meaning = 'Windows could not read or write a file: the drive (or the USB drive) has errors or was unplugged'; Fix = @('If you install from a USB drive: plug it into another port, or copy the whole folder to drive C: and start it from there.', 'Check drive C: - open File Explorer > This PC, right-click C: > Properties > Tools > Check.', $restart) }
    }
    if ($win -eq 1058 -or $n -eq 30068 -or $log -contains '30068') {
        return @{ Id = 'SETUP-SERVICE-OFF'; Retry = $false; Meaning = 'the Windows service that installs Office is switched off'; Fix = @('Press Windows+R, type services.msc and press Enter.', 'Double-click "Microsoft Office Click-to-Run Service", set "Startup type" to Automatic and click OK.', $restart) }
    }
    if ($win -eq 1618 -or $n -eq 17003 -or $say -match 'installation is in progress|already being installed|already installing|0-1018') {
        return @{ Id = 'SETUP-BUSY'; Retry = $true; Meaning = 'another installation, update or removal is running'; Fix = @('Wait until it is finished and close other installer windows.', $restart) }
    }
    if ($n -in 30143, 30175 -or $log -contains '30143' -or $log -contains '30175' -or $say -match 'Office 2013 product') {
        return @{ Id = 'SETUP-OFFICE-2013'; Retry = $false; Meaning = 'parts of Office 2013 block the installation'; Fix = @('Open Settings > Apps > Installed apps and uninstall everything of Office 2013.', $restart) }
    }
    if ($say -match '(32|64)-bit (programs installed|applications)|Windows Installer based|first uninstall the following') {
        return @{ Id = 'SETUP-CONFLICT'; Retry = $false; Meaning = "another Office product blocks the installation. Microsoft's message: $($Digest.Body)"; Fix = @('Open Settings > Apps > Installed apps and uninstall the products named in the message.', $restart) }
    }
    if ($win -eq 1603) {
        return @{ Id = 'SETUP-CONFLICT'; Retry = $true; Meaning = 'Windows did not allow the installation, usually because another Office version or a 32-bit Office part is still there'; Fix = @('Open Settings > Apps > Installed apps, search for "Office" and "Access database engine" and uninstall what you find.', $restart) }
    }
    if ($n -eq 30182) {
        return @{ Id = 'SETUP-FILE'; Retry = $true; Meaning = 'the installer could not read one of the downloaded files'; Fix = @('Pause security programs other than Windows Security.', 'If you install from a USB drive, copy the whole folder to drive C: and start it from there.', $restart) }
    }
    if ($win -in 12002, 12007, 12009, 12029, 12030, 12031, 12152, 12157, 12163, 12175, 59, 64, 121, 1231 -or $n -in 30125, 30180, 30183 -or $hex -match '^(8019|80200)' -or $say -match 'download a required file|connected to the internet') {
        return @{ Id = 'SETUP-NETWORK'; Retry = $true; Meaning = 'the installer could not reach Microsoft''s servers or lost the connection'; Fix = @(Get-NetFix 'connect') + 'Then run this script again. Complete files are not downloaded again.' }
    }
    if ($hex -match '^(800B|8009)' -or $say -match 'verify the signature') {
        return @{ Id = 'SETUP-TRUST'; Retry = $true; Meaning = 'Windows could not confirm a Microsoft signature'; Fix = @('Check the date: Settings > Time & language > Date & time > Sync now.', 'Install all updates in Settings > Windows Update.', $restart) }
    }
    if ($win -in 5, 740, 1314) {
        return @{ Id = 'SETUP-ACCESS'; Retry = $true; Meaning = 'Windows or a security program refused access'; Fix = @('Pause security programs other than Windows Security (Norton, McAfee, Avast, ...).', $restart) }
    }
    if ($win -in 32, 33, 1224) {
        return @{ Id = 'SETUP-IN-USE'; Retry = $true; Meaning = 'a file is in use by another program'; Fix = @('Close all other programs.', $restart) }
    }
    if ($win -in 1602, 1223, 995) { return @{ Id = 'SETUP-CANCELLED'; Retry = $false; Meaning = 'the installation was cancelled'; Fix = @('Run this script again.') } }
    if ($n -eq 17004 -or $say -match 'newer version of Setup') {
        return @{ Id = 'SETUP-TOO-OLD'; Retry = $false; Meaning = 'this copy of setup.exe is too old for these files'; Fix = @('Connect the PC to the internet and run this script again. It then gets the current setup.exe from Microsoft.') }
    }
    $known = @{
        17000 = 'the Office installer service did not start'; 17001 = 'the Office installer service did not accept the job'; 17002 = 'the Office installer could not finish'
        30015 = 'the installation stopped in its last steps'; 30029 = 'the Office installer needs a restart'; 30033 = 'the Office installer needs a restart'; 30088 = 'the Office installer had a general problem'
        30094 = 'the Office installer could not handle its temporary files'; 30102 = 'Windows could not write the Office files'; 30103 = 'Windows could not write the Office files'
        30145 = 'the Office installer needs a restart'; 30169 = 'the Office installer needs a restart'; 30174 = 'existing Office files are damaged'
    }
    $mean = 'the Office installer stopped with a code that has no special explanation'
    if ($known.ContainsKey([int]$n)) { $mean = $known[[int]$n] }
    return @{ Id = 'SETUP-FAILED'; Retry = $true; Meaning = $mean; Fix = @($restart) }
}

function Get-LastResort {
    return @("If it fails again, use Microsoft's offline installer: download $script:ImageUrl (5.5 GB), double-click the file, open the folder Office and double-click Setup64.exe.")
}

# ==================================================================================================
#  The main steps
# ==================================================================================================
function Test-Admin { return ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) }

function Get-FullFolder([string]$Path) {
    # A full path without quotes and without a backslash at the end (except for a drive such as E:\).
    $p = $Path.Trim().Trim('"').Trim()
    if ($p -match '^[A-Za-z]:$') { return "$p\" }
    if (-not [IO.Path]::IsPathRooted($p)) { $p = Join-Path (Get-Location -PSProvider FileSystem).ProviderPath $p }
    $p = [IO.Path]::GetFullPath($p)
    if ($p.Length -gt 3) { $p = $p.TrimEnd('\') }
    return $p
}

function Start-AsAdmin {
    # Restarts the script in 64-bit Windows PowerShell as administrator. Returns $true when a restart
    # was done (its result is in $script:Exit) and $false when this window can do the work itself.
    $is64 = [Environment]::Is64BitProcess -or -not [Environment]::Is64BitOperatingSystem
    $ok = $is64 -and $PSVersionTable.PSVersion.Major -eq 5 -and $Host.Name -eq 'ConsoleHost' -and (Test-Admin)
    if ($ok) { return $false }
    if (-not $PSCommandPath) { Stop-Script -Id 'NOT-A-FILE' -Problem 'The script must be saved as a file first.' -Fix @("Save it as $script:ScriptName in your Downloads folder and start that file.") }
    if ($Hop -ge 3) { Stop-Script -Id 'NO-ADMIN' -Problem 'The script could not get administrator rights.' -Fix @('Click Start, type "powershell", choose "Run as administrator" on the right.', "Paste this line and press Enter: powershell -ExecutionPolicy Bypass -File `"$PSCommandPath`"") }
    foreach ($p in @($PSCommandPath, $Folder)) {
        $net = $p -like '\\*'
        if (-not $net -and $p -match '^[A-Za-z]:') { try { $net = (New-Object IO.DriveInfo ($p.Substring(0, 2) + '\')).DriveType -eq [IO.DriveType]::Network } catch { $net = $false } }
        if ($net) { Stop-Script -Id 'NETWORK-DRIVE' -Problem "$p is on a network drive. Windows hides network drives from programs that run as administrator." -Fix @('Copy the script (and the Office folder, if you have one) to this PC or a USB drive and start it there.') }
    }
    $line = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Hop $($Hop + 1)"
    if ($Folder) { $line += " -Folder `"$((Get-FullFolder $Folder) -replace '\\$', '')`"" }
    if ($DownloadOnly) { $line += ' -DownloadOnly' }
    if ($CheckOnly) { $line += ' -CheckOnly' }
    $dir = 'System32'; if (-not $is64) { $dir = 'SysNative' }
    $exe = "$env:SystemRoot\$dir\WindowsPowerShell\v1.0\powershell.exe"
    $o = @{ FilePath = $exe; ArgumentList = $line; PassThru = $true }
    if ($is64) {
        $o.Verb = 'RunAs'
        Write-Host ''
        Write-Host 'Windows now asks: "Do you want to allow this app to make changes to your device?"' -ForegroundColor Cyan
        Write-Host 'Click YES. (App name: Windows PowerShell.) The installation then runs in a new window.' -ForegroundColor Cyan
    }
    try { $p = Start-Process @o }
    catch {
        Stop-Script -Id 'NO-ADMIN' -Code 2 -Problem "The script was not allowed to run as administrator ($((Get-RootError $_.Exception).Message))." -Fix @('Run the script again and click Yes when Windows asks.', 'If Windows asks for a password, an administrator of this PC has to type it in.')
    }
    $code = $null
    try { $null = $p.Handle; $p.WaitForExit(); $code = $p.ExitCode } catch { Write-Verbose 'result not available' }
    if ($null -eq $code) { $script:Exit = 0; return $true }                    # the other window says what happened
    $script:Exit = [int]$code
    $text = @{ 0 = 'The other window has finished without problems.'; 2 = 'Cancelled. Nothing was installed.'; 3 = 'A restart of the PC is needed. Then run the script again.' }[$script:Exit]
    if (-not $text) { $text = "The script stopped before it was finished. The log is in $env:SystemDrive\OfficeHome2024\Logs." }
    Write-Host ''
    Write-Host $text -ForegroundColor Cyan
    return $true
}

function Initialize-Folders {
    # Prepares C:\OfficeHome2024 on this PC. Only administrators may change files there, so that no other
    # program can swap a file that is about to run as administrator. Everyone may read and copy it.
    $why = ''
    foreach ($b in "$env:SystemDrive\OfficeHome2024", (Join-Path $env:TEMP 'OfficeHome2024')) {
        try {
            New-Folder $b
            $null = [IO.Directory]::CreateDirectory("$b\Logs")
            $script:Log = "$b\Logs\Install-$((Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv)).log"
            [IO.File]::AppendAllText($script:Log, '', $script:Utf8)
            $script:Base = $b
            $null = Invoke-Tool "$script:Sys32\icacls.exe" "`"$b`" /inheritance:r /grant:r *S-1-5-32-544:(OI)(CI)F *S-1-5-18:(OI)(CI)F *S-1-5-32-545:(OI)(CI)RX" 60
            break
        }
        catch { $why = (Get-RootError $_.Exception).Message; $script:Log = '' }
    }
    if (-not $script:Base) { Stop-Script -Id 'NO-FOLDER' -Problem "The folder $env:SystemDrive\OfficeHome2024 cannot be created or written to: $why" -Fix @('Check that drive C: has free space.', 'Pause security programs other than Windows Security, then run this script again.') }
    $script:Work = "$script:Base\Work"
    foreach ($d in @(Get-ChildItem -LiteralPath $script:Base -Directory -Filter 'Work-*' -ErrorAction SilentlyContinue)) { $null = Remove-Path $d.FullName }
    if (-not (Remove-Path $script:Work)) { $script:Work = "$script:Base\Work-$((Get-Date).ToString('HHmmss', $script:Inv))" }
    New-Folder $script:Work
}

function Get-ProblemText($Check) {
    $n = @($Check.Bad.Keys)
    $t = @($n | Select-Object -First 3 | ForEach-Object { "$_ ($($Check.Bad[$_]))" }) -join '; '
    if ($n.Count -gt 3) { $t += "; and $($n.Count - 3) more" }
    return $t
}

function Find-OfficeFiles {
    # Looks for a complete set of files: the given folder, the script's own folder (USB drive), C:\OfficeHome2024.
    # Sets $script:Source and returns the check result of the complete set, or nothing.
    $list = @()
    if ($Folder) { $list += Get-FullFolder $Folder } elseif ($PSScriptRoot) { $list += Get-FullFolder $PSScriptRoot }
    $list += $script:Base
    $script:Source = $script:Base
    if ($Folder) { $script:Source = $list[0] }
    foreach ($d in ($list | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath (Join-Path $d 'Office\Data'))) { continue }
        Write-Status INFO "Office files found in $d. Checking them completely (this can take a few minutes)..."
        $c = Test-OfficeFiles $d
        if ($c.Ok) { $script:Source = $d; Write-Status OK "All Office files are there and undamaged (version $($c.Version))"; return $c }
        Write-Status WARN "The files in $d are not complete yet: $(Get-ProblemText $c)."
    }
}

function Repair-OfficeFiles {
    # Downloads exactly the missing or damaged files, directly from Microsoft, and can continue after
    # interruptions. Every file is checked against Microsoft's signature or signed checksum.
    param($Check)
    $scheme = 'http'; if ($script:Net.Https) { $scheme = 'https' }
    $data = Join-Path $script:Source 'Office\Data'
    for ($round = 1; $round -le 3; $round++) {
        foreach ($n in @($Check.Bad.Keys | Sort-Object { $_ -match '\.dat$' }, { $_ })) {      # small files first
            if ($n -notmatch '^[\w.\\-]+$') { continue }
            $file = Join-Path $data $n
            $sum = ''
            if ($n -match '\.dat$') {
                if (-not $Check.Hash.ContainsKey($n)) { continue }                                  # its checksum comes with a small file first
                $sum = $Check.Hash[$n]
                if ((Test-Path -LiteralPath $file) -and -not (Test-Path -LiteralPath "$file.part")) { Invoke-Patiently $file { [IO.File]::Move($file, "$file.part") } }     # continue where it broke off
            }
            elseif (Test-Path -LiteralPath "$file.part") { $null = Remove-Path "$file.part" }
            Save-Url "${scheme}://$script:Cdn/Office/Data/$($n -replace '\\', '/')" $file $sum (Split-Path $n -Leaf)
        }
        $Check = Test-OfficeFiles $script:Source
        if ($Check.Ok) { break }
    }
    return $Check
}

function Save-OfficeFiles {
    # Downloads all Office files with setup.exe /download, checks them, and repairs what is missing.
    # setup.exe starts a half-downloaded file again from the beginning. So after an interrupted run
    # the script first continues those files itself.
    $xml = Write-SetupXml -Kind download
    $v64 = Join-Path $script:Source 'Office\Data\v64.cab'
    if ($script:Net.Latest -and (Test-Path -LiteralPath $v64) -and (Get-CabVersion $v64) -ne $script:Net.Latest) { $null = Remove-Path $v64 }      # files of an older version: get the current one
    $half = @(Get-ChildItem -LiteralPath (Join-Path $script:Source "Office\Data\$($script:Net.Latest)") -Filter 'stream*' -File -ErrorAction SilentlyContinue | Where-Object { $_.Length -gt 50MB }).Count
    for ($try = 1; $try -le 4; $try++) {
        $run = $null
        if ($script:Net.Http -and $script:Net.List -and -not ($half -and $try -eq 1)) {
            Write-Status INFO "Downloading all Office files with Microsoft's setup.exe (about 3.6 GB, attempt $try). This takes 5 minutes to 2 hours, depending on your connection."
            $run = Invoke-Setup -Mode download -Xml $xml -Label 'Downloading'
            if ($run.Ended -eq 'region' -or "$($run.Digest.Check)" -like 'Regional*') {
                Resolve-Region                                       # comes back only when there is no objection (any more)
                $c = Test-OfficeFiles $script:Source
                if ($c.Ok) { return $c }
                if ($try -eq 4) { Stop-Script -Id 'REGION-BLOCKED' -Problem "Microsoft's setup.exe refuses the download: Microsoft does not allow it in the country where it sees this PC." -Fix (Get-RegionFix) }
                continue
            }
            if ($run.Ended -eq 'stalled') { Write-Status WARN 'The download did not move for 15 minutes and was stopped.' }
            elseif ($run.Code) {
                $h = Get-ErrorHelp $run.Code $run.Digest
                Write-Status WARN "setup.exe reported a problem ($(Get-CodeText $run.Code)): $($h.Meaning)."
                if ($h.Id -in 'SETUP-DISK-FULL', 'SETUP-DISK-ERROR') { Stop-Script -Id $h.Id -Problem "The download stopped: $($h.Meaning)." -Fix $h.Fix }
            }
        }
        Write-Status INFO 'Checking the files...'
        $c = Test-OfficeFiles $script:Source
        if ($c.Ok) { return $c }
        if ($run) {
            Write-Status WARN "Not complete yet: $(Get-ProblemText $c)."
            $script:Net = Test-Internet
            Assert-Internet
        }
        Write-Status INFO 'Fetching the missing files directly from Microsoft. Interrupted files continue where they stopped.'
        $c = Repair-OfficeFiles $c
        if ($c.Ok) { return $c }
    }
    Stop-Script -Id 'FILES-INCOMPLETE' -Problem "The Office files are still not complete: $(Get-ProblemText $c)." -Fix @(@(Get-NetFix 'connect') + 'Run this script again. Files that are complete are kept.')
}

function Save-Kit([string]$Version, [bool]$New) {
    # Makes the folder usable on another PC: script, start file, setup.exe and the list of files.
    # Writes only what is missing or has changed.
    $put = {
        param([string]$Name, [byte[]]$Bytes)
        $f = Join-Path $script:Source $Name
        if (-not (Test-Path -LiteralPath $f) -or [BitConverter]::ToString([IO.File]::ReadAllBytes($f)) -ne [BitConverter]::ToString($Bytes)) { [IO.File]::WriteAllBytes($f, $Bytes) }
    }
    try {
        foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $script:Source 'Office\Data') -Recurse -File -Filter '*.part' -ErrorAction SilentlyContinue)) { $null = Remove-Path $f.FullName }      # no longer needed
        if ($New -or -not (Test-Path -LiteralPath (Join-Path $script:Source 'File list.txt'))) {
            & $put 'File list.txt' ([Text.Encoding]::ASCII.GetBytes((@(Get-FileNames $script:Source $Version) -join "`r`n") + "`r`n"))
        }
        $setup = Join-Path $script:Source 'setup.exe'
        if ($New -or -not (Test-SetupExe $setup).Ok) { [IO.File]::Copy((Join-Path $script:Work 'setup.exe'), $setup, $true) }
        if ($PSCommandPath) { & $put $script:ScriptName ([IO.File]::ReadAllBytes($PSCommandPath)) }
        $cmd = @('@echo off', 'title Install Office Home 2024', "if exist `"%~dp0$script:ScriptName`" goto run", "echo The file $script:ScriptName is missing. Copy the WHOLE folder and try again.", 'pause', 'exit /b 1', ':run',
            "`"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe`" -NoProfile -ExecutionPolicy Bypass -File `"%~dp0$script:ScriptName`" %*", 'if errorlevel 1 pause')
        & $put $script:StartName ([Text.Encoding]::ASCII.GetBytes(($cmd -join "`r`n") + "`r`n"))
        $script:KitOk = $true
    }
    catch { $script:KitOk = $false; Add-LogLine "  the files for another PC could not be written: $((Get-RootError $_.Exception).Message)" }
}

function Get-InstallResult {
    # Is Office Home 2024 registered, and are Word, Excel and PowerPoint really there and genuine?
    $cfg = "$script:C2R\Configuration"
    $r = New-Object psobject -Property @{ Ok = $false; Registered = $false; Version = "$(Get-Reg $cfg 'VersionToReport')"; Bits = "$(Get-Reg $cfg 'Platform')"; Found = @(); Missing = @() }
    $r.Registered = @("$(Get-Reg $cfg 'ProductReleaseIds')" -split ',' | ForEach-Object { $_.Trim() }) -contains $script:Product
    $dir = "$(Get-Reg $cfg 'InstallationPath')"; if (-not $dir) { $dir = "$env:ProgramFiles\Microsoft Office" }
    foreach ($a in $script:Apps.Keys) {
        $s = Test-MicrosoftFile (Join-Path $dir "root\Office16\$($script:Apps[$a])")
        if ($s.Ok) { $r.Found += $a } else { $r.Missing += "$a ($($s.Why))" }
    }
    $r.Ok = $r.Registered -and -not $r.Missing.Count
    return $r
}

function Wait-InstallResult([int]$Minutes) {
    # setup.exe can end a moment before the Office service has finished.
    $end = (Get-Minutes) + $Minutes
    while ($true) {
        $r = Get-InstallResult
        if (($r.Ok -and -not (Get-Reg $script:C2R 'ExecutingScenario')) -or (Get-Minutes) -ge $end) { Clear-Live; return $r }
        Write-Live '       Waiting for the Office service to finish...'
        Start-Sleep -Seconds 5
    }
}

function Install-Office([string]$Version, $Plan) {
    $xml = Write-SetupXml -Kind install -Version $Version
    for ($try = 1; $try -le 3; $try++) {
        Wait-OtherInstallers
        Assert-OfficeClosed
        Write-Status INFO "Installing $script:Title from $script:Source (attempt $try). This takes about 5 to 40 minutes."
        $run = Invoke-Setup -Mode configure -Xml $xml -Label 'Installing'
        if ($run.Ended -eq 'left') { Stop-Script -Id 'INSTALL-SLOW' -Problem 'The installation was still running when you stopped waiting. It was not cut off.' -Fix @('Leave the PC on for another hour, then restart it.', 'Run this script again. It checks whether Office is complete and continues if not.') }
        if ($run.Ended -eq 'waiting') {
            $c = Test-OfficeFiles $script:Source
            if (-not $c.Ok) { Stop-Script -Id 'FILES-DAMAGED' -Problem "The installer cannot read its files any more: $(Get-ProblemText $c)." -Fix @("If they are on a USB drive, plug it in again. Better: copy the folder to drive C: and start it from there.", 'Restart the PC and run this script again. It replaces damaged files.') }
            Write-Status WARN "Microsoft's installer waits for the internet, although all files are here. Remains of an earlier installation usually cause this."
            if ($try -lt 3 -and (Clear-OfficeRemains $Plan)) { continue }
            Stop-Script -Id 'INSTALL-WAITS' -Problem "Microsoft's installer waits for the internet instead of using the saved files." -Fix @(@('Run this script again and answer Y when it offers to clear away the unfinished installation.',
                'Or connect the PC to the internet and leave it on for an hour. The installer then continues by itself. Run this script again to check the result.') + @(Get-LastResort))
        }
        if ("$($run.Digest.Check)" -like 'Regional*' -and $try -lt 3 -and -not (Get-InstallResult).Ok) { Resolve-Region; continue }
        $wait = 1; if ($run.Code -in 0, 3010, 1641) { $wait = 4 }
        $r = Wait-InstallResult $wait
        if ($r.Ok) {
            if ($run.Code -notin 0, $null) { Add-LogLine "  Office is complete although setup.exe ended with $(Get-CodeText $run.Code)" }
            if ($run.Code -in 3010, 1641) { Write-Status WARN 'Windows wants a restart to finish. Please restart the PC before you use Office.' }
            return $r
        }
        $h = Get-ErrorHelp $run.Code $run.Digest
        $what = "The installation did not finish ($(Get-CodeText $run.Code)): $($h.Meaning)."
        if ($r.Missing.Count -and $run.Code -eq 0) { $what = "setup.exe reported success, but something is missing: $($r.Missing -join '; ')." }
        if ($h.Id -eq 'REGION-BLOCKED') { Stop-Script -Id $h.Id -Problem $what -Fix $h.Fix }
        if (-not $h.Retry -or $try -eq 3) { Stop-Script -Id $h.Id -Problem $what -Fix @(@($h.Fix) + @(Get-LastResort)) }
        Write-Status WARN $what
        if ($try -eq 1) { Write-Status INFO 'Trying once more in 20 seconds.'; Start-Sleep -Seconds 20 }
        else {
            Write-Status INFO 'A damaged or half-finished Office on this PC often causes this.'
            if (-not (Clear-OfficeRemains $Plan)) { Stop-Script -Id $h.Id -Problem $what -Fix @(@($h.Fix) + @(Get-LastResort)) }
        }
        $c = Test-OfficeFiles $script:Source
        if (-not $c.Ok) { Stop-Script -Id 'FILES-DAMAGED' -Problem "The Office files are no longer complete: $(Get-ProblemText $c)." -Fix @('Run this script again. It replaces the damaged files.', 'If this repeats, check the drive for errors or use another USB drive.') }
    }
}

function Write-Success($Result) {
    Write-Status STEP "$script:Title is installed"
    foreach ($a in $Result.Found) { Write-Status OK "$a is installed" }
    $menu = "$env:ProgramData\Microsoft\Windows\Start Menu\Programs"
    $no = @($script:Apps.Keys | Where-Object { -not (Test-Path -Path "$menu\*$_*.lnk") })
    if ($no.Count) { Write-Status WARN "Not in the Start menu yet: $($no -join ', '). It can take a few minutes, or restart the PC." }
    Add-LogLine "  version $($Result.Version), $($Result.Bits)"
    Write-Status INFO 'Next: open Word from the Start menu and activate Office with your own license (sign in with the Microsoft account that owns it, or enter your product key).'
}

function Write-KitHint([string]$Version) {
    $size = Get-FolderMB (Join-Path $script:Source 'Office')
    if ($script:KitOk -and $script:Source -like "$env:SystemDrive*") {
        Write-Status INFO "For another PC: copy the whole folder $script:Source to a USB drive ($([Math]::Round($size / 1000, 1)) GB). On the other PC, open that folder and double-click `"$script:StartName`"."
        foreach ($d in @(Get-ChildItem -LiteralPath (Join-Path $script:Source 'Office\Data') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '16.*' -and $_.Name -ne $Version })) {
            Write-Status INFO "The folder $($d.FullName) has files of an older version. You can delete it to save space."
        }
        Write-Status INFO "If you do not need the files any more, you can delete the folder $script:Source."
    }
}

function Invoke-Steps {
    # ---- 1. Check this PC
    Write-Status STEP 'Step 1 of 5: Checking this PC'
    $script:Net = Test-Internet
    Assert-Windows
    Assert-Clock
    Write-NetResult
    Repair-HostsFile
    $plan = @{ Must = @(); Stay = @() }
    $done = Get-InstallResult
    if (-not $DownloadOnly -and -not $done.Ok) {
        if ((Test-EngineWaits) -and @(Get-BusyInstallers).Count) { Confirm-Clearing (Get-OfficeState) $plan }      # a hanging installation would block everything else
        Wait-OtherInstallers
        $done = Get-InstallResult                                                                                  # the other installer may have done the job
    }
    if (-not $DownloadOnly -and $done.Ok) {
        Write-Success $done
        Write-Status INFO 'There was nothing left to do.'
        return
    }
    Assert-Region
    if (-not $DownloadOnly) {
        Assert-NoPendingRestart
        Assert-Services
        $state = Get-OfficeState
        $plan = Get-OfficePlan $state
        if (-not $state.Items.Count) { Write-Status OK 'No other Office version is installed' }
        if ($done.Registered) { Add-LogLine "  Office Home 2024 is registered, but: $($done.Missing -join '; ')" }
        Confirm-Removal $plan
        Confirm-Clearing $state $plan
        Assert-OfficeClosed
    }

    # ---- 2. Files that are already there
    Write-Status STEP 'Step 2 of 5: Looking for Office files that are already saved'
    $files = Find-OfficeFiles
    if ($files -and -not $DownloadOnly) {
        $stay = @($plan.Stay | Where-Object { $_.Kind -eq 'C2R' })
        if ($stay.Count -and $state.Version -and [version]$state.Version -gt [version]$files.Version) {
            Write-Status WARN 'The saved files are older than the Office products that stay on this PC. Newer files are needed.'
            $files = $null; $script:Source = $script:Base
        }
    }
    if (-not $files) {
        $have = 0; if ($script:Net.Latest) { $have = Get-FolderMB (Join-Path $script:Source "Office\Data\$($script:Net.Latest)") }
        if (-not (Test-Path -LiteralPath (Join-Path $script:Source 'Office\Data'))) { Write-Status INFO 'No saved Office files yet. They will be downloaded.' }
        Assert-Internet
        Assert-Disk $script:Source ([Math]::Max(1, $script:FullMB - $have))
    }
    else { Assert-Disk $script:Source 0 }
    if ($CheckOnly) {
        if ($script:Found) { Stop-Script -Id 'CHECK-FOUND' -Problem "The check found $script:Found problem(s), see above. Nothing was changed." -Fix @('Follow the steps above. Then run this script again without -CheckOnly.') }
        Write-Status STEP 'The check is finished. Nothing was changed. No problem was found that stops the installation.'
        return
    }

    # ---- 3. Microsoft's setup.exe
    Write-Status STEP 'Step 3 of 5: Getting Microsoft''s setup.exe and the Office files'
    try { New-Folder $script:Source } catch { Stop-Script -Id 'NO-FOLDER' -Problem "The folder $script:Source cannot be created." -Fix @('Check the drive letter and that the drive is not write-protected, then run this script again.') }
    Get-SetupExe
    if ($plan.Must.Count -and ($script:Net.Http -or $script:Net.Https)) { $null = Update-ServerCountry }      # no old Office is removed before it is clear that the new one is allowed here
    if ((Get-Region).BadServer) { Resolve-Region }
    $new = -not $files
    if ($new) {
        $files = Save-OfficeFiles
        Write-Status OK "All Office files are saved and checked (version $($files.Version))"
    }
    Save-Kit $files.Version $new
    if ($DownloadOnly) {
        Write-Status STEP "The files are ready in $script:Source"
        Write-KitHint $files.Version
        return
    }

    # ---- 4. Old Office versions
    Write-Status STEP 'Step 4 of 5: Removing old Office versions'
    if ($plan.Must.Count) {
        Wait-OtherInstallers
        Assert-OfficeClosed
        Remove-OldOffice $plan
        Confirm-Clearing (Get-OfficeState) $plan
    }
    else { Write-Status OK 'Nothing has to be removed' }

    # ---- 5. Install and check
    Write-Status STEP "Step 5 of 5: Installing $script:Title"
    Assert-Disk $script:Source 0
    $r = Install-Office $files.Version $plan
    Write-Success $r
    Write-KitHint $files.Version
}

function Write-Failure($Record) {
    # Shows every failure in the same way: what happened, what to do, where the log is.
    $e = $Record.Exception
    while ($e.InnerException -and -not $e.Data.Contains('Id')) { $e = $e.InnerException }
    if ($e.Data.Contains('Id')) {
        $id = "$($e.Data['Id'])"; $fix = @("$($e.Data['Fix'])" -split "`n" | Where-Object { $_ }); $script:Exit = [int]$e.Data['Code']; $text = $e.Message
    }
    else {
        $script:Exit = 1; $id = 'UNEXPECTED'; $text = "Something unexpected happened: $($e.Message)"
        $fix = @('Restart the PC and run this script again. It continues where it stopped.', 'If it happens again, send the log.')
        if ($e.HResult -in -2147024784, -2147024857) { $id = 'DISK-FULL'; $text = 'The drive is full.'; $fix = @(Get-DiskFix) + 'Run this script again.' }
        Add-LogLine "  $($e.GetType().FullName) at line $($Record.InvocationInfo.ScriptLineNumber): $("$($Record.InvocationInfo.Line)".Trim())"
        Add-LogLine "  $("$($Record.ScriptStackTrace)" -replace '\s*\r?\n', ' <- ')"
    }
    Write-Host ''
    Write-Status STOP $text
    Write-Fix $fix
    Write-Status INFO "Error ID: $id"
}

function Start-Main {
    $lock = $null; $owner = $false
    try {
        try { $Host.UI.RawUI.WindowTitle = "Install $script:Title" } catch { Write-Verbose 'no window title' }
        if ($env:OS -ne 'Windows_NT') { Stop-Script -Id 'NOT-WINDOWS' -Problem 'This script only works on Windows.' }
        if (Start-AsAdmin) { return }
        $env:PSModulePath = "$PSHOME\Modules;$env:ProgramFiles\WindowsPowerShell\Modules"       # only the modules that belong to Windows
        try { $lock = New-Object Threading.Mutex($false, 'Global\Install-OfficeHome2024') } catch { $lock = $null }
        if ($lock) { try { $owner = $lock.WaitOne(0) } catch { $owner = $true } }                  # an error means: left over from a crashed run
        if (-not $owner) { Stop-Script -Id 'ALREADY-RUNNING' -Problem 'This script is already running in another window.' -Fix @('Continue in the other window. If you cannot find it, restart the PC and run this script again.') }
        Initialize-Folders
        Write-Host ''
        Write-Host "  Install Microsoft $script:Title (64-bit, English)" -ForegroundColor Cyan
        Write-Host "  Log file: $script:Log"
        Write-Host '  Please keep this window open. You can run the script again at any time.'
        Add-LogLine "Script version $script:Release started. PowerShell $($PSVersionTable.PSVersion), hop $Hop, options: folder='$Folder' download-only=$DownloadOnly check-only=$CheckOnly"
        Set-KeepAwake $true
        Set-MouseMarking $false
        Invoke-Steps
        $script:Exit = 0
    }
    catch { Write-Failure $_ }
    finally {
        Set-KeepAwake $false
        Set-MouseMarking $true
        if ($lock) { if ($owner) { try { $lock.ReleaseMutex() } catch { Write-Verbose 'not held' } }; $lock.Dispose() }
        Add-LogLine "Script ended with result $script:Exit"
    }
    if ($script:Log) {
        Write-Host ''
        Write-Host "  Log file: $script:Log"
        if ($script:Exit -eq 1) {
            $a = Read-Answer 'Press Enter to open the log (to copy and send it). Type N to close'
            if ($null -ne $a -and $a -notmatch '^N') { try { Start-Process "$script:Sys32\notepad.exe" "`"$script:Log`"" } catch { Write-Host "  Please open it yourself: $script:Log" } }
        }
        else { $null = Read-Answer 'Press Enter to close this window' }
    }
    elseif ($script:Exit -ne 0) { $null = Read-Answer 'Press Enter to close' }
}

# When the file is started normally, run. When it is loaded by a test (". file"), only define the functions.
if ($MyInvocation.InvocationName -ne '.') {
    $null = Start-Main
    exit $script:Exit
}
