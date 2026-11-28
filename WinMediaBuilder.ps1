<#
.SYNOPSIS
    WinMedia Builder - builds FAT32-ready Windows installation media: splits install.wim,
    rebuilds a bootable ISO, and writes a bootable USB stick.

.DESCRIPTION
    Takes a Windows ISO (or a bare install.wim/.esd), splits the image into <4 GB .swm parts so the
    media can live on a FAT32 USB stick (required for plain UEFI boot), and rebuilds a *new* bootable
    ISO. The source file is opened read-only and is never modified.

    Optionally prepares a USB stick: wipes it via diskpart, creates an active FAT32 boot partition
    (capped at 32 GB, since format.com will not make a larger FAT32 volume) plus an optional NTFS
    partition for the remaining space, and copies the media across.

    Everything runs in a background runspace, so the window stays responsive and streams live output.

.PARAMETER SourcePath
    Optional. Pre-fills the source ISO/WIM/ESD path.

.PARAMETER WorkRoot
    Optional. Scratch folder for the extracted media. Needs ~1.1x the source size.

.PARAMETER OutputRoot
    Optional. Folder the new ISO / .swm set is written to. Never the same as the source folder.

.PARAMETER LogDirectory
    Optional. Folder for the run log.

.PARAMETER SplitSizeMB
    Optional. Max size per .swm part. Default 4000 (safe for FAT32's 4 GiB file limit).

.PARAMETER Cli
    Run without the window. Examples:

      # Split and rebuild an ISO
      .\WinMediaBuilder.ps1 -Cli -SourcePath D:\ISO\Win11.iso

      # Download Windows 11 Business (da-dk), keep Enterprise, add HP drivers, the latest
      # cumulative update, Danish + .NET 3.5, an Autopilot profile, then write USB disk 2
      .\WinMediaBuilder.ps1 -Cli -Download -Language da-dk -Editions Enterprise `
          -DriverModel 'HP:EliteBook 840 14 inch G10' -Updates -DynamicUpdates `
          -LanguageSource D:\ISO\LOF.iso -AddLanguage da-dk -DefaultLanguage da-DK -Feature NetFx3 `
          -AutopilotJson .\AutopilotConfigurationFile.json -AutopilotHashScript -UsbDisk 2

      # Look things up
      .\WinMediaBuilder.ps1 -Cli -ListDownloads -Language da-dk
      .\WinMediaBuilder.ps1 -Cli -ListEditions -SourcePath D:\ISO\Win11.iso
      .\WinMediaBuilder.ps1 -Cli -FindDriver 'Latitude 7440'
      .\WinMediaBuilder.ps1 -Cli -ListUsb

    Exit code 0 = success, 1 = failed, 2 = invalid arguments.

.PARAMETER Editions
    Editions to keep, by edition ID (Professional, Enterprise, Education), name or index.

.PARAMETER DriverModel
    A model to download drivers for from the Dell, HP or Lenovo catalog, e.g. 'HP:EliteBook 840 G10'
    or just 'Latitude 7440'. Must match one model; use -FindDriver to look it up.

.PARAMETER UpdatePath
    A folder with .msu/.cab updates for Windows. Optional subfolders SafeOS (WinRE) and Setup (setup files).

.PARAMETER LanguageSource
    The "Languages and Optional Features" ISO or folder, needed for -AddLanguage and most -Feature values.

.PARAMETER Feature
    NetFx3, a Windows optional feature name, or a capability name (contains ~~~~).

.NOTES
    Requires: Windows PowerShell 5.1 or PowerShell 7+ (Windows), local administrator
             (Mount-DiskImage and diskpart), Windows ADK Deployment Tools (oscdimg.exe)
             for the ISO rebuild.
    Author:  Simon Skotheimsvik
    Version: 4.0
#>

[CmdletBinding()]
param(
    [string]$SourcePath,
    [string]$WorkRoot,
    [string]$OutputRoot,
    [string]$LogDirectory,
    [ValidateRange(100, 32000)]
    [int]$SplitSizeMB = 4000,

    # ---- command-line mode (no window) ----
    [switch]$Cli,
    [switch]$Download,
    [ValidateSet('Windows 11', 'Windows 10')][string]$Product = 'Windows 11',
    [string]$Language = 'en-us',
    [ValidateSet('x64', 'ARM64')][string]$Architecture = 'x64',
    [ValidateSet('Business', 'Consumer')][string]$EditionGroup = 'Business',
    [string[]]$Editions,
    [string[]]$DriverPath,
    [string[]]$DriverModel,
    [switch]$Updates,
    [switch]$DynamicUpdates,
    [string[]]$UpdatePath,
    [string[]]$LanguageSource,
    [string[]]$AddLanguage,
    [string]$DefaultLanguage,
    [string[]]$Feature,
    [string]$AutopilotJson,
    [switch]$AutopilotHashScript,
    [int]$UsbDisk = -1,
    [switch]$NoNtfs,
    [switch]$Yes,
    [switch]$KeepWorkFolder,
    [switch]$Sha256,
    [switch]$ListEditions,
    [switch]$ListDownloads,
    [switch]$ListUsb,
    [string]$FindDriver,
    [string]$ScreenshotPath
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

#region ---------------------------------------------------------------- Constants

# AppName is the display name; AppSlug is the space-free form used for every path,
# folder and filename so nothing has to be quoted or escaped downstream.
$script:AppName    = 'WinMedia Builder'
$script:AppSlug    = 'WinMediaBuilder'
$script:AppVersion = '4.0'

# Pinned ADK download link (same URL as winget's Microsoft.WindowsADK manifest).
# ADK 10.1.28000.3481 (October 2026). Only the Deployment Tools feature is installed: it holds
# oscdimg.exe. The WinPE add-on is not needed - the boot files come from the Windows media.
$script:AdkFwLink   = 'https://go.microsoft.com/fwlink/?linkid=2337875'
$script:AdkFeatures = 'OptionId.DeploymentTools'
$script:AdkDocsUrl  = 'https://learn.microsoft.com/en-us/windows-hardware/get-started/adk-install'

$script:SettingsPath = Join-Path $env:APPDATA "$($script:AppSlug)\settings.json"

$script:StepsSplit = @(
    'Validate environment',
    'Get Windows media',
    'Locate Windows image',
    'Customize image',
    'Split image into .swm parts',
    'Rebuild bootable ISO',
    'Verify and clean up'
)

$script:StepsUsb = @(
    'Validate target disk',
    'Partition and format (diskpart)',
    'Copy media to USB',
    'Verify'
)

# diskpart/format.com refuse to create a FAT32 volume larger than 32 GB, so the boot
# partition is capped and the remainder optionally handed to NTFS.
$script:Fat32MaxMB = 32000

#endregion

#region ---------------------------------------------------------------- Engine
# Dot-sourced into this scope AND injected verbatim into the worker runspace, so the
# same code path is used whether it is called from the UI thread or the background thread.

$Engine = {

    # ---- logging / UI messaging -------------------------------------------------
    # $script:WimLogPath and $script:WimQueue are set per-scope by the host.

    function Write-WimLog {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)][AllowEmptyString()][string]$Message,
            [ValidateSet('Info', 'Ok', 'Warn', 'Error', 'Cmd', 'Raw')][string]$Level = 'Info'
        )
        $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        $line = if ($Level -eq 'Raw') { $Message } else { '{0}  {1,-5}  {2}' -f $stamp, $Level.ToUpper(), $Message }

        if ($script:WimLogPath) {
            # Never let a logging failure abort the run.
            try { Add-Content -LiteralPath $script:WimLogPath -Value $line -Encoding UTF8 -ErrorAction Stop } catch { }
        }
        if ($script:WimQueue) {
            $script:WimQueue.Enqueue([pscustomobject]@{ Kind = 'Log'; Level = $Level; Text = $line })
        }
        else {
            Write-Host $line
        }
    }

    function Send-WimUi {
        param([Parameter(Mandatory)][hashtable]$Payload)
        if ($script:WimQueue) { $script:WimQueue.Enqueue([pscustomobject]$Payload); return }
        # Command-line mode: print step changes and coarse progress.
        if ($script:WimCliSteps -and $Payload.Kind -eq 'Step' -and $Payload.State -ne 'Pending') {
            $d = if ($Payload.Detail) { " - $($Payload.Detail)" } else { '' }
            Write-Host ('==> {0}: {1}{2}' -f $script:WimCliSteps[$Payload.Index], $Payload.State, $d) -ForegroundColor Cyan
        }
        elseif ($script:WimCliSteps -and $Payload.Kind -eq 'Progress' -and $Payload.Percent -ge 0) {
            $bucket = [int][Math]::Floor($Payload.Percent / 10) * 10
            $key = "$($Payload.Text -replace ':.*$', '')|$bucket"
            if ($key -ne $script:WimCliLastProgress) {
                $script:WimCliLastProgress = $key
                Write-Host ('    {0,3}%  {1}' -f $bucket, $Payload.Text) -ForegroundColor DarkGray
            }
        }
    }

    function Set-WimStep {
        param(
            [Parameter(Mandatory)][int]$Index,
            [Parameter(Mandatory)][ValidateSet('Pending', 'Running', 'Done', 'Failed', 'Skipped')][string]$State,
            [string]$Detail = ''
        )
        Send-WimUi @{ Kind = 'Step'; Index = $Index; State = $State; Detail = $Detail }
    }

    function Set-WimProgress {
        param([double]$Percent = -1, [string]$Text = '')
        Send-WimUi @{ Kind = 'Progress'; Percent = $Percent; Text = $Text }
    }

    # ---- environment ------------------------------------------------------------

    function Test-WimElevated {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole(
            [Security.Principal.WindowsBuiltInRole]::Administrator)
    }

    function Get-WimOscdimgPath {
        <# Locates oscdimg.exe. Prefers the native architecture, falls back to a registry-driven
           lookup of the ADK install root so non-default ADK locations still work. #>
        $kitRoots = @()
        foreach ($hive in 'HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots',
                          'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows Kits\Installed Roots') {
            try {
                $v = (Get-ItemProperty -Path $hive -Name 'KitsRoot10' -ErrorAction Stop).KitsRoot10
                if ($v) { $kitRoots += $v }
            }
            catch { }
        }
        $kitRoots += 'C:\Program Files (x86)\Windows Kits\10\'
        $kitRoots += 'C:\Program Files\Windows Kits\10\'

        $archOrder = switch ($env:PROCESSOR_ARCHITECTURE) {
            'ARM64' { @('arm64', 'amd64', 'x86') }
            'x86'   { @('x86', 'amd64') }
            default { @('amd64', 'x86', 'arm64') }
        }

        foreach ($root in ($kitRoots | Select-Object -Unique)) {
            foreach ($arch in $archOrder) {
                $candidate = Join-Path $root "Assessment and Deployment Kit\Deployment Tools\$arch\Oscdimg\oscdimg.exe"
                if (Test-Path -LiteralPath $candidate) { return $candidate }
            }
        }
        return $null
    }

    function Get-WimFreeSpaceBytes {
        param([Parameter(Mandatory)][string]$Path)
        $root = [System.IO.Path]::GetPathRoot((Resolve-WimFullPath $Path))
        try { return (New-Object System.IO.DriveInfo($root)).AvailableFreeSpace }
        catch { return -1 }
    }

    function Resolve-WimFullPath {
        param([Parameter(Mandatory)][string]$Path)
        [System.IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($Path))
    }

    function Test-WimSyncedPath {
        <# Large scratch files inside OneDrive/Dropbox get uploaded. Warn, do not block. #>
        param([Parameter(Mandatory)][string]$Path)
        $p = $Path.ToLowerInvariant()
        foreach ($marker in 'onedrive', 'dropbox', 'google drive', 'icloud') {
            if ($p -like "*$marker*") { return $true }
        }
        return $false
    }

    function Format-WimSize {
        param([Parameter(Mandatory)][double]$Bytes)
        $units = 'B', 'KB', 'MB', 'GB', 'TB'
        $i = 0
        while ($Bytes -ge 1024 -and $i -lt $units.Count - 1) { $Bytes /= 1024; $i++ }
        '{0:N2} {1}' -f $Bytes, $units[$i]
    }

    # ---- process runner ---------------------------------------------------------

    function Invoke-WimProcess {
        <#  Runs a console tool and streams its output.

            Two things this has to get right:
            * stderr is drained asynchronously from the moment the process starts. Draining stdout
              to EOF first and only then reading stderr deadlocks as soon as the child fills the
              stderr pipe buffer - which DISM does on exactly the error paths that matter.
            * stdout is read in async chunks with a 100 ms timeout rather than a blocking Read(),
              so Cancel still works for tools that go quiet for minutes (oscdimg's UDF write).

            Lines are assembled manually on CR *or* LF so carriage-return progress output
            (DISM, oscdimg) is surfaced instead of arriving as one giant line at the end.
            Returns the process exit code, or -1 if it was killed. #>
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)][string]$FilePath,
            [Parameter(Mandatory)][string]$Arguments,
            [scriptblock]$OnLine,
            [hashtable]$Sync
        )

        Write-WimLog "> $FilePath $Arguments" -Level Cmd

        $psi = [System.Diagnostics.ProcessStartInfo]::new()
        $psi.FileName               = $FilePath
        $psi.Arguments              = $Arguments
        $psi.UseShellExecute        = $false
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError  = $true
        $psi.CreateNoWindow         = $true

        $proc = [System.Diagnostics.Process]::new()
        $proc.StartInfo = $psi
        $null = $proc.Start()

        $errTask  = $proc.StandardError.ReadToEndAsync()
        $out      = $proc.StandardOutput
        $buffer   = [char[]]::new(4096)
        $sb       = [System.Text.StringBuilder]::new()
        $readTask = $null
        $killed   = $false

        try {
            while ($true) {
                if ($null -eq $readTask) { $readTask = $out.ReadAsync($buffer, 0, $buffer.Length) }

                $completed = $false
                try { $completed = $readTask.Wait(100) }
                catch { break }   # stream faulted / closed

                if ($completed) {
                    $count = $readTask.Result
                    $readTask = $null
                    if ($count -le 0) { break }

                    for ($i = 0; $i -lt $count; $i++) {
                        $ch = $buffer[$i]
                        if ($ch -eq "`n" -or $ch -eq "`r") {
                            if ($sb.Length -gt 0) {
                                $line = $sb.ToString().Trim()
                                $null = $sb.Clear()
                                if ($line -and $OnLine) { & $OnLine $line }
                            }
                        }
                        else {
                            $null = $sb.Append($ch)
                        }
                    }
                }

                if ($Sync -and $Sync.Cancel -and -not $proc.HasExited) {
                    Write-WimLog "Cancellation requested - terminating $([System.IO.Path]::GetFileName($FilePath))." -Level Warn
                    try { $proc.Kill() } catch { }
                    $killed = $true
                    break
                }
            }

            if (-not $killed -and $sb.Length -gt 0 -and $OnLine) { & $OnLine $sb.ToString().Trim() }

            $proc.WaitForExit()

            if (-not $killed) {
                $stdErr = ''
                try { $stdErr = $errTask.Result } catch { }
                if ($stdErr) {
                    # oscdimg writes its progress ("12% complete") to stderr - drop that noise.
                    $stdErr = ($stdErr -replace '(\d+% complete)+', ' ' -replace 'Scanning source tree \(\d+ files in \d+ directories\)', ' ').Trim()
                    if ($stdErr) { Write-WimLog $stdErr -Level Warn }
                }
            }
            return $proc.ExitCode
        }
        finally {
            $proc.Dispose()
        }
    }

    # ---- ADK --------------------------------------------------------------------

    function Install-WimAdk {
        <# Installs ONLY the "Deployment Tools" feature of the Windows ADK - the part that holds
           oscdimg.exe, the one ADK tool this script uses. The full ADK is several GB; this is a
           fraction of that. The WinPE add-on is not needed: the boot files (etfsboot.com,
           efisys.bin) come from the Windows media itself.

           1. winget, with --override so the installer gets our feature list instead of its
              default "install everything" behaviour.
           2. If winget is missing, blocked, or reports "already installed" while oscdimg is still
              absent (an ADK without Deployment Tools), the Microsoft installer is downloaded
              directly, its Microsoft signature is checked, and it is run with the same switches. #>
        [CmdletBinding()]
        param([hashtable]$Sync)

        # adksetup.exe switches: silent, no reboot, no telemetry, Deployment Tools only, with a log.
        $logDir = Join-Path $env:TEMP "$($script:AppSlug)\adk"
        $null = New-Item -ItemType Directory -Path $logDir -Force
        $setupLog = Join-Path $logDir 'adksetup.log'
        $adkSwitches = "/quiet /norestart /ceip off /features $($script:AdkFeatures) /log `"$setupLog`""

        if (Get-WimOscdimgPath) {
            Write-WimLog 'oscdimg.exe is already installed - nothing to do.' -Level Ok
            return $true
        }

        # Swapping the ADK's DISM while an image is mounted breaks that mount: the new DISM
        # cannot commit or discard an image the old one mounted (it loops on 0xc144012f).
        $mountedImages = @()
        try { $mountedImages = @(Get-WindowsImage -Mounted -ErrorAction Stop) } catch { }
        if ($mountedImages.Count) {
            throw ("A Windows image is mounted at {0}. Installing the ADK now would replace DISM in the middle of that job. Let it finish (or run 'dism /Cleanup-Mountpoints'), then try again." -f (($mountedImages | ForEach-Object { $_.Path }) -join ', '))
        }

        $winget = Get-Command winget.exe -ErrorAction SilentlyContinue
        if ($winget) {
            Write-WimLog 'Installing Windows ADK Deployment Tools with winget (only the essential feature).' -Level Info
            # --override replaces winget's installer switches completely, so /quiet must be in it.
            # The log path is left out here: --override takes one quoted value and must not contain quotes.
            $override = "/quiet /norestart /ceip off /features $($script:AdkFeatures)"
            $wgArgs = "install --id Microsoft.WindowsADK --exact --source winget --silent " +
                      "--accept-package-agreements --accept-source-agreements --disable-interactivity " +
                      "--override `"$override`""
            $code = Invoke-WimProcess -FilePath $winget.Source -Arguments $wgArgs -Sync $Sync -OnLine {
                param($l) if ($l.Trim()) { Write-WimLog $l -Level Raw }
            }
            if ($Sync -and $Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
            if (Get-WimOscdimgPath) {
                Write-WimLog 'Windows ADK Deployment Tools installed.' -Level Ok
                return $true
            }
            # -1978335189 (0x8A15002B) = already installed: an ADK is there but without Deployment Tools.
            Write-WimLog "winget finished (exit $code) but oscdimg.exe is still missing - using the Microsoft installer directly." -Level Warn
        }
        else {
            Write-WimLog 'winget is not available - downloading the Microsoft installer directly.' -Level Info
        }

        $target = Join-Path $logDir 'adksetup.exe'
        Write-WimLog "Downloading adksetup.exe from Microsoft ($($script:AdkFwLink))..." -Level Info
        $oldPref = $ProgressPreference
        $ProgressPreference = 'SilentlyContinue'   # 10-50x faster Invoke-WebRequest
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            Invoke-WebRequest -Uri $script:AdkFwLink -OutFile $target -UseBasicParsing -MaximumRedirection 10
        }
        finally { $ProgressPreference = $oldPref }
        if (-not (Test-Path -LiteralPath $target)) { throw 'Download of adksetup.exe failed.' }

        # Never run a downloaded installer that is not signed by Microsoft.
        $sig = Get-AuthenticodeSignature -LiteralPath $target
        if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
            Remove-Item -LiteralPath $target -Force -ErrorAction SilentlyContinue
            throw "adksetup.exe is not validly signed by Microsoft (status: $($sig.Status)). It was deleted and not run."
        }
        Write-WimLog 'Signature OK (Microsoft Corporation).' -Level Ok

        Write-WimLog 'Installing Deployment Tools only - adksetup downloads just that feature. This takes a few minutes.' -Level Info
        Set-WimProgress -Percent -1 -Text 'Installing Windows ADK Deployment Tools...'
        $code = Invoke-WimProcess -FilePath $target -Arguments $adkSwitches -Sync $Sync -OnLine {
            param($l) if ($l.Trim()) { Write-WimLog $l -Level Raw }
        }
        # 0 = OK, 3010 = OK but a restart is pending.
        if ($code -ne 0 -and $code -ne 3010) {
            throw ("adksetup.exe exited with code $code. See $setupLog. If an older Windows ADK is installed, " +
                   "open Settings > Apps, choose Windows Assessment and Deployment Kit > Modify, and tick Deployment Tools.")
        }
        if (-not (Get-WimOscdimgPath)) { throw "The installer finished but oscdimg.exe was not found. See $setupLog." }
        Write-WimLog 'Windows ADK Deployment Tools installed.' -Level Ok
        return $true
    }

    # ---- USB target -------------------------------------------------------------

    function Get-WimUsbDisk {
        <#  Returns only disks on the USB bus, and never the disk Windows boots from.
            Deliberately conservative: this feature destroys data, so a USB SSD in a fixed-
            reporting enclosure being absent from the list is the correct failure mode. #>
        [CmdletBinding()]
        param()

        $sysDisk = $null
        try {
            $sysDrive = ($env:SystemDrive).TrimEnd(':')
            $sysDisk = (Get-Partition -DriveLetter $sysDrive -ErrorAction Stop).DiskNumber
        }
        catch { }

        $out = @()
        foreach ($d in (Get-Disk -ErrorAction SilentlyContinue)) {
            if ($d.BusType -ne 'USB') { continue }
            if ($null -ne $sysDisk -and $d.Number -eq $sysDisk) { continue }
            if ($d.IsBoot -or $d.IsSystem) { continue }

            $letters = @(Get-Partition -DiskNumber $d.Number -ErrorAction SilentlyContinue |
                    Where-Object { $_.DriveLetter } | ForEach-Object { "$($_.DriveLetter):" })

            $out += [pscustomobject]@{
                Number       = $d.Number
                FriendlyName = $d.FriendlyName
                SerialNumber = "$($d.SerialNumber)".Trim()
                SizeBytes    = $d.Size
                SizeText     = (Format-WimSize $d.Size)
                Letters      = ($letters -join ' ')
                Display      = '[Disk {0}]  {1}  -  {2}{3}' -f $d.Number, $d.FriendlyName, (Format-WimSize $d.Size),
                                 $(if ($letters) { "  ($($letters -join ' '))" } else { '' })
            }
        }
        # No unary comma here: callers wrap in @() themselves, and emitting a single nested
        # array silently breaks every downstream Count / Where-Object / property access.
        $out | Sort-Object Number
    }

    function Test-WimBootableMedia {
        <# A stick with no boot loader is a wasted wipe. Check before destroying anything. #>
        param([Parameter(Mandatory)][string]$Path)
        $bios = Test-Path -LiteralPath (Join-Path $Path 'bootmgr')
        $uefi = Test-Path -LiteralPath (Join-Path $Path 'efi\boot\bootx64.efi')
        $arm  = Test-Path -LiteralPath (Join-Path $Path 'efi\boot\bootaa64.efi')
        if (-not ($bios -or $uefi -or $arm)) {
            throw "The media at '$Path' contains no boot loader (no bootmgr, no efi\boot\boot*.efi). It would not produce a bootable stick, so the disk was left untouched. Point at a full set of Windows media, not just the .swm files."
        }
    }

    function Test-WimFat32Payload {
        <# Nothing on a FAT32 stick may be >= 4 GiB. Fail before wiping the disk, not after. #>
        param([Parameter(Mandatory)][string]$Path)
        $big = @(Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue |
                Where-Object { $_.Length -ge 4GB })
        if ($big) {
            $names = ($big | ForEach-Object { "$($_.Name) ($(Format-WimSize $_.Length))" }) -join ', '
            throw "These files are 4 GiB or larger and cannot be copied to FAT32: $names. Run the split first."
        }
    }

    function Invoke-WimUsbPrep {
        <#  Wipes the selected disk and lays down:
              partition 1 - primary, FAT32, active, capped at 32 GB (boot + setup media)
              partition 2 - primary, NTFS, remaining space (optional)
            Then robocopies the media across.

            diskpart is used rather than the Storage cmdlets because this is the sequence
            that is documented, reproducible by hand, and verifiable in the log. #>
        [CmdletBinding()]
        param([Parameter(Mandatory)][hashtable]$Job, [Parameter(Mandatory)][hashtable]$Sync)

        $mountedIso = $null
        $result = @{ Success = $false; Message = ''; OutputPath = '' }

        function Assert-NotCancelled {
            if ($Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
        }

        try {
            # === Step 0: validate ==============================================
            Set-WimStep 0 Running
            Set-WimProgress -Percent -1 -Text 'Validating target disk'

            Write-WimLog "$($script:AppName) $($script:AppVersion) - USB preparation started." -Level Info

            if (-not (Test-WimElevated)) { throw 'Administrator rights are required to partition a disk.' }

            $diskNumber = [int]$Job.DiskNumber
            $all  = @(Get-WimUsbDisk)
            $disk = @($all | Where-Object { $_.Number -eq $diskNumber })[0]
            if (-not $disk) {
                throw "Disk $diskNumber is no longer present as a removable USB disk. Refresh the list and try again."
            }

            # Disk numbers are recycled. Between confirmation and execution (which can be 30+
            # minutes when chained after a split) the user may have swapped sticks, so re-verify
            # the identity that was actually confirmed - not just the number.
            if ($Job.ExpectSerial -or $Job.ExpectSize) {
                $sameSerial = (-not $Job.ExpectSerial) -or ($disk.SerialNumber -eq $Job.ExpectSerial)
                $sameSize   = (-not $Job.ExpectSize) -or ([long]$disk.SizeBytes -eq [long]$Job.ExpectSize)
                $sameName   = (-not $Job.ExpectName) -or ($disk.FriendlyName -eq $Job.ExpectName)
                if (-not ($sameSerial -and $sameSize -and $sameName)) {
                    throw "Disk $diskNumber is not the disk you confirmed. Confirmed: '$($Job.ExpectName)' $(Format-WimSize ([long]$Job.ExpectSize)) serial '$($Job.ExpectSerial)'. Present: '$($disk.FriendlyName)' $($disk.SizeText) serial '$($disk.SerialNumber)'. Nothing was erased."
                }
            }

            Write-WimLog "Target: $($disk.Display)" -Level Warn
            Write-WimLog "Serial: '$($disk.SerialNumber)'" -Level Info
            Write-WimLog 'ALL DATA ON THIS DISK WILL BE DESTROYED.' -Level Warn

            # Resolve the media source: a folder is used as-is, an ISO is mounted read-only.
            $media = Resolve-WimFullPath $Job.MediaPath
            if (-not (Test-Path -LiteralPath $media)) { throw "Media source not found: $media" }

            if ((Get-Item -LiteralPath $media).PSIsContainer) {
                $mediaRoot = $media
            }
            else {
                if ([System.IO.Path]::GetExtension($media).ToLowerInvariant() -ne '.iso') {
                    throw 'Media source must be a folder or an ISO file.'
                }
                Write-WimLog "Mounting media ISO read-only: $media" -Level Info
                $null = Mount-DiskImage -ImagePath $media -StorageType ISO -Access ReadOnly -PassThru
                $mountedIso = $media
                $vol = $null
                for ($try = 0; $try -lt 20 -and -not $vol; $try++) {
                    $vol = Get-DiskImage -ImagePath $media | Get-Volume |
                        Where-Object { $_.DriveLetter } | Select-Object -First 1
                    if (-not $vol) { Start-Sleep -Milliseconds 250 }
                }
                if (-not $vol) { throw 'The media ISO mounted but exposed no drive letter.' }
                $mediaRoot = "$($vol.DriveLetter):\"
            }

            Write-WimLog "Media source: $mediaRoot" -Level Info
            Test-WimFat32Payload -Path $mediaRoot
            Test-WimBootableMedia -Path $mediaRoot

            $mediaBytes = (Get-ChildItem -LiteralPath $mediaRoot -Recurse -File -Force -ErrorAction SilentlyContinue |
                    Measure-Object -Property Length -Sum).Sum
            if (-not $mediaBytes) { throw "Media source is empty: $mediaRoot" }
            Write-WimLog "Media size: $(Format-WimSize $mediaBytes)" -Level Info

            $bootMB = [Math]::Min($script:Fat32MaxMB, [int]([Math]::Floor($disk.SizeBytes / 1MB)) - 8)
            if (($bootMB * 1MB) -lt $mediaBytes) {
                throw "The media is $(Format-WimSize $mediaBytes) but the FAT32 boot partition can only be $(Format-WimSize ($bootMB * 1MB)). Use a larger stick."
            }

            $remainderMB = [int]([Math]::Floor($disk.SizeBytes / 1MB)) - $bootMB - 8
            $wantNtfs = [bool]$Job.CreateNtfsRemainder -and $remainderMB -gt 1024

            Set-WimStep 0 Done
            Assert-NotCancelled

            # === Step 1: partition and format ==================================
            Set-WimStep 1 Running
            Set-WimProgress -Percent -1 -Text 'Partitioning and formatting'

            $lines = @(
                "select disk $diskNumber"
                'clean'
                'convert mbr noerr'   # redundant after clean, but harmless and explicit; noerr so
                                      # an already-MBR disk does not abort the rest of the script
                "create partition primary size=$bootMB"
                'select partition 1'
                "format fs=fat32 quick label=$($Job.BootLabel)"
                'active'
                'assign'
            )
            if ($wantNtfs) {
                $lines += @(
                    'create partition primary'
                    'select partition 2'
                    "format fs=ntfs quick label=$($Job.DataLabel)"
                    'assign'
                )
                Write-WimLog "Second partition: NTFS, $(Format-WimSize ($remainderMB * 1MB))" -Level Info
            }
            $lines += 'list partition'

            $scriptFile = Join-Path $env:TEMP ("$($script:AppSlug)_diskpart_{0}.txt" -f ([guid]::NewGuid().ToString('N')))
            Set-Content -LiteralPath $scriptFile -Value $lines -Encoding ASCII

            Write-WimLog 'diskpart script:' -Level Info
            foreach ($l in $lines) { Write-WimLog "    $l" -Level Raw }

            try {
                $code = Invoke-WimProcess -FilePath "$env:SystemRoot\System32\diskpart.exe" `
                    -Arguments "/s `"$scriptFile`"" -Sync $Sync -OnLine {
                    param($line) Write-WimLog $line -Level Raw
                }
            }
            finally {
                Remove-Item -LiteralPath $scriptFile -Force -ErrorAction SilentlyContinue
            }

            Assert-NotCancelled
            if ($code -ne 0) { throw "diskpart failed with exit code $code. The disk may be left in a partially modified state." }

            # Do not trust diskpart's text output - ask the storage stack where the volume landed.
            $bootVol = $null
            for ($try = 0; $try -lt 24 -and -not $bootVol; $try++) {
                Start-Sleep -Milliseconds 500
                $bootVol = Get-Partition -DiskNumber $diskNumber -ErrorAction SilentlyContinue |
                    Where-Object { $_.PartitionNumber -eq 1 -and $_.DriveLetter } |
                    Select-Object -First 1
            }
            if (-not $bootVol) { throw 'The FAT32 partition was created but Windows did not assign it a drive letter.' }

            $usbRoot = "$($bootVol.DriveLetter):"
            $fs = (Get-Volume -DriveLetter $bootVol.DriveLetter).FileSystem
            Write-WimLog "Boot partition ready at $usbRoot ($fs)" -Level Ok
            if ($fs -ne 'FAT32') { throw "Partition 1 formatted as '$fs', not FAT32. Aborting before copy." }

            Set-WimStep 1 Done
            Assert-NotCancelled

            # === Step 2: copy ==================================================
            Set-WimStep 2 Running
            Set-WimProgress -Percent 0 -Text 'Copying media to USB'

            $totalFiles = @(Get-ChildItem -LiteralPath $mediaRoot -Recurse -File -Force -ErrorAction SilentlyContinue).Count
            Write-WimLog "Copying $totalFiles files to $usbRoot" -Level Info

            $counter = @{ Done = 0 }
            # A bare "X:" means "current directory on X:", not its root - so drive roots are
            # emitted unquoted with a trailing backslash (they cannot contain spaces anyway).
            $rcSrc = if ($mediaRoot -match '^[A-Za-z]:\\?$') { $mediaRoot.TrimEnd('\') + '\' }
                     else { '"' + $mediaRoot.TrimEnd('\') + '"' }
            $rcArgs = '{0} {1}\ /E /COPY:DAT /R:1 /W:2 /NP /NJH /NJS /NDL /BYTES' -f $rcSrc, $usbRoot.TrimEnd('\')
            $rc = Invoke-WimProcess -FilePath "$env:SystemRoot\System32\robocopy.exe" -Arguments $rcArgs -Sync $Sync -OnLine {
                param($line)
                $counter.Done++
                if ($totalFiles -gt 0) {
                    $n = [Math]::Min($counter.Done, $totalFiles)
                    Set-WimProgress -Percent (($n / $totalFiles) * 100) -Text "Copying: $n / $totalFiles files"
                }
            }

            Assert-NotCancelled
            if ($rc -ge 8) { throw "robocopy failed with exit code $rc while writing to the USB stick." }

            Set-WimStep 2 Done

            # === Step 3: verify ================================================
            Set-WimStep 3 Running
            Set-WimProgress -Percent -1 -Text 'Verifying'

            $missing = @()
            foreach ($p in 'sources', 'boot', 'efi') {
                if ((Test-Path -LiteralPath (Join-Path $mediaRoot $p)) -and
                    -not (Test-Path -LiteralPath (Join-Path "$usbRoot\" $p))) { $missing += $p }
            }
            if ($missing) { throw "Missing from the USB after copy: $($missing -join ', ')" }

            $bootMgr = Test-Path -LiteralPath (Join-Path "$usbRoot\" 'bootmgr')
            $efiBoot = Test-Path -LiteralPath (Join-Path "$usbRoot\" 'efi\boot\bootx64.efi')
            Write-WimLog "bootmgr present: $bootMgr    efi\boot\bootx64.efi present: $efiBoot" -Level Info
            if (-not $bootMgr -and -not $efiBoot) {
                Write-WimLog 'Neither bootmgr nor efi\boot\bootx64.efi is on the stick - it may not boot.' -Level Warn
            }

            $swm = @(Get-ChildItem -LiteralPath (Join-Path "$usbRoot\" 'sources') -Filter '*.swm' -File -ErrorAction SilentlyContinue)
            if ($swm) { Write-WimLog "$($swm.Count) .swm part(s) on the stick." -Level Ok }

            Set-WimStep 3 Done
            Set-WimProgress -Percent 100 -Text 'USB ready'

            $result.Success = $true
            $result.OutputPath = "$usbRoot\"
            $result.Message = "USB ready at $usbRoot.`n`nFAT32 boot partition: $(Format-WimSize ($bootMB * 1MB))" +
                $(if ($wantNtfs) { "`nNTFS data partition: $(Format-WimSize ($remainderMB * 1MB))" } else { '' })
            return $result
        }
        catch [System.OperationCanceledException] {
            Write-WimLog 'USB preparation cancelled. The disk may be partially modified.' -Level Warn
            $result.Message = 'Cancelled. The target disk may be left partially modified - re-run to finish.'
            return $result
        }
        catch {
            Write-WimLog "FAILED: $($_.Exception.Message)" -Level Error
            $result.Message = $_.Exception.Message
            return $result
        }
        finally {
            if ($mountedIso) {
                try { Dismount-DiskImage -ImagePath $mountedIso -ErrorAction Stop | Out-Null }
                catch { Write-WimLog "Could not dismount $mountedIso : $($_.Exception.Message)" -Level Warn }
            }
        }
    }

    # ---- main pipeline ----------------------------------------------------------

    # ---- servicing tools ----------------------------------------------------------

    # Defaults so StrictMode never trips over a variable the host has not set (yet).
    foreach ($v in 'WimLogPath', 'WimQueue', 'WimCliSteps', 'WimCliLastProgress', 'OscdimgPath') {
        if (-not (Get-Variable -Name $v -Scope Script -ErrorAction SilentlyContinue)) { Set-Variable -Name $v -Scope Script -Value $null }
    }

    # Microsoft's Media Creation Tool catalogs (products.cab): every Windows ESD, per language,
    # architecture and edition group, with SHA1 checksums.
    $script:WindowsCatalogs = [ordered]@{
        'Windows 11' = 'https://go.microsoft.com/fwlink/?LinkId=2156292'
        'Windows 10' = 'https://go.microsoft.com/fwlink/?LinkId=841361'
    }
    $script:DriverCatalogs = @{
        Dell   = 'https://downloads.dell.com/catalog/DriverPackCatalog.cab'
        HP     = 'https://hpia.hpcloud.hp.com/downloads/driverpackcatalog/HPClientDriverPackCatalog.cab'
        Lenovo = 'https://download.lenovo.com/cdrt/td/catalogv2.xml'
    }
    $script:LanguageCapabilities = 'Basic', 'Handwriting', 'OCR', 'Speech', 'TextToSpeech'

    function Get-WimDismPath {
        <# Servicing an image needs a DISM at least as new as the image. The ADK's DISM is usually
           newer than the host's (for example a Server 2022 host servicing Windows 11 24H2). #>
        $osc = Get-WimOscdimgPath
        if ($osc) {
            $candidate = Join-Path (Split-Path (Split-Path $osc -Parent) -Parent) 'DISM\dism.exe'
            if (Test-Path -LiteralPath $candidate) { return $candidate }
        }
        return "$env:SystemRoot\System32\dism.exe"
    }

    function Invoke-WimDism {
        <# Runs DISM with live progress. Throws on failure; with -NoThrow it returns the exit code instead. #>
        param(
            [Parameter(Mandatory)][string]$Arguments,
            [Parameter(Mandatory)][string]$Text,
            [hashtable]$Sync,
            [switch]$NoThrow
        )
        $code = Invoke-WimProcess -FilePath (Get-WimDismPath) -Arguments "/English $Arguments" -Sync $Sync -OnLine {
            param($line)
            if ($line -match '(\d+(?:[.,]\d+)?)\s*%') {
                Set-WimProgress -Percent ([double]($Matches[1] -replace ',', '.')) -Text $Text
            }
            elseif ($line.Trim() -and $line -notmatch '^\[[\s=%.]*\]$') {
                Write-WimLog $line -Level Raw
            }
        }
        if ($Sync -and $Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
        if ($NoThrow) { return $code }
        if ($code -ne 0 -and $code -ne 3010) {
            throw ("DISM failed with exit code {0} (0x{1:X8}) while: {2}. Details are in {3}\Logs\DISM\dism.log." -f $code, $code, $Text, $env:SystemRoot)
        }
        # Nothing is returned on success, so callers never leak exit codes into their own output.
    }

    function Get-WimArchName {
        param($Value)
        switch ([int]$Value) { 0 { 'x86' } 5 { 'arm' } 9 { 'x64' } 12 { 'arm64' } default { "$Value" } }
    }

    function Get-WimImageInfo {
        <# One object per image in a WIM/ESD, with the details that need a per-index query. #>
        param([Parameter(Mandatory)][string]$Path)
        foreach ($im in @(Get-WindowsImage -ImagePath $Path)) {
            $d = Get-WindowsImage -ImagePath $Path -Index $im.ImageIndex
            [pscustomobject]@{
                Index            = [int]$im.ImageIndex
                Name             = $im.ImageName
                EditionId        = $d.EditionId
                Version          = "$($d.Version)"
                Architecture     = Get-WimArchName $d.Architecture
                InstallationType = $d.InstallationType
                Languages        = @($d.Languages)
                Size             = [long]$im.ImageSize
            }
        }
    }

    function Mount-WimIsoReadOnly {
        <# Mounts an ISO read-only and returns its drive root ("E:\"). #>
        param([Parameter(Mandatory)][string]$Path)
        $null = Mount-DiskImage -ImagePath $Path -StorageType ISO -Access ReadOnly -PassThru
        for ($try = 0; $try -lt 40; $try++) {
            $vol = Get-DiskImage -ImagePath $Path | Get-Volume | Where-Object { $_.DriveLetter } | Select-Object -First 1
            if ($vol) { return [pscustomobject]@{ Root = "$($vol.DriveLetter):\"; Label = $vol.FileSystemLabel } }
            Start-Sleep -Milliseconds 250
        }
        Dismount-DiskImage -ImagePath $Path -ErrorAction SilentlyContinue | Out-Null
        throw "The ISO $Path mounted but no drive letter appeared."
    }

    function Get-WimSourceImages {
        <# Lists the editions in an ISO, WIM or ESD without changing anything. #>
        param([Parameter(Mandatory)][string]$SourcePath)
        $ext = [System.IO.Path]::GetExtension($SourcePath).ToLowerInvariant()
        if ($ext -ne '.iso') { return @(Get-WimImageInfo $SourcePath) }
        $m = Mount-WimIsoReadOnly $SourcePath
        try {
            foreach ($n in 'install.wim', 'install.esd') {
                $p = Join-Path $m.Root "sources\$n"
                if (Test-Path -LiteralPath $p) { return @(Get-WimImageInfo $p) }
            }
            throw 'This ISO has no sources\install.wim or install.esd - it does not look like Windows installation media.'
        }
        finally { Dismount-DiskImage -ImagePath $SourcePath -ErrorAction SilentlyContinue | Out-Null }
    }

    # ---- downloads ---------------------------------------------------------------

    function Save-WimDownload {
        <# Streams a URL to disk with progress and Cancel. A file already in the cache is reused when
           its hash matches. Downloads go to <file>.partial and are renamed only after the hash check. #>
        param(
            [Parameter(Mandatory)][string]$Url,
            [Parameter(Mandatory)][string]$Path,
            [string]$Hash,
            [string]$HashType = 'SHA256',
            [string]$Text = 'Downloading',
            [hashtable]$Sync
        )
        $name = [System.IO.Path]::GetFileName($Path)
        $null = New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force

        if (Test-Path -LiteralPath $Path) {
            if (-not $Hash) { Write-WimLog "Using cached $name." -Level Ok; return $Path }
            Set-WimProgress -Percent -1 -Text "Checking cached $name"
            if ((Get-FileHash -LiteralPath $Path -Algorithm $HashType).Hash -eq $Hash.ToUpperInvariant()) {
                Write-WimLog "Using cached $name (checksum OK)." -Level Ok
                return $Path
            }
            Remove-Item -LiteralPath $Path -Force
        }

        Add-Type -AssemblyName System.Net.Http -ErrorAction SilentlyContinue
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $tmp = "$Path.partial"
        Write-WimLog "Downloading $name" -Level Info
        Write-WimLog "  from $Url" -Level Raw
        $client = [System.Net.Http.HttpClient]::new()
        $client.Timeout = [TimeSpan]::FromHours(12)
        $client.DefaultRequestHeaders.UserAgent.ParseAdd("$($script:AppSlug)/$($script:AppVersion)")
        try {
            $resp = $client.GetAsync($Url, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
            if (-not $resp.IsSuccessStatusCode) { throw "Download failed: HTTP $([int]$resp.StatusCode) for $Url" }
            $total = $resp.Content.Headers.ContentLength
            $in = $resp.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
            $out = [System.IO.File]::Create($tmp)
            try {
                $buf = New-Object byte[] (1MB)
                $done = [long]0
                $lastPct = -1
                $sw = [Diagnostics.Stopwatch]::StartNew()
                while (($n = $in.Read($buf, 0, $buf.Length)) -gt 0) {
                    $out.Write($buf, 0, $n)
                    $done += $n
                    if ($Sync -and $Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
                    if ($total -and $total -gt 20MB) {
                        $pct = [int][Math]::Floor(($done * 100.0) / $total)
                        if ($pct -ne $lastPct) {
                            $lastPct = $pct
                            $rate = if ($sw.Elapsed.TotalSeconds -gt 1) { ' - {0}/s' -f (Format-WimSize ($done / $sw.Elapsed.TotalSeconds)) } else { '' }
                            Set-WimProgress -Percent $pct -Text ("{0}: {1} of {2}{3}" -f $Text, (Format-WimSize $done), (Format-WimSize $total), $rate)
                        }
                    }
                }
            }
            finally { $out.Dispose(); if ($in) { $in.Dispose() } }
        }
        catch {
            Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
            throw
        }
        finally { $client.Dispose() }

        if ($Hash) {
            Set-WimProgress -Percent -1 -Text "Verifying $name"
            $got = (Get-FileHash -LiteralPath $tmp -Algorithm $HashType).Hash
            if ($got -ne $Hash.ToUpperInvariant()) {
                Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
                throw "Checksum mismatch for $name ($HashType expected $Hash, got $got). The file was deleted."
            }
            Write-WimLog "$name downloaded, $HashType checksum OK." -Level Ok
        }
        Move-Item -LiteralPath $tmp -Destination $Path -Force
        return $Path
    }

    function Get-WimCachedCatalog {
        <# Downloads a small catalog file at most once a day and returns the local path. #>
        param([Parameter(Mandatory)][string]$Url, [Parameter(Mandatory)][string]$Path, [hashtable]$Sync)
        if ((Test-Path -LiteralPath $Path) -and ((Get-Date) - (Get-Item -LiteralPath $Path).LastWriteTime).TotalHours -lt 24) {
            return $Path
        }
        Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
        return (Save-WimDownload -Url $Url -Path $Path -Text 'Downloading catalog' -Sync $Sync)
    }

    function Expand-WimCab {
        <# Extracts a cab with expand.exe. ExpectFile handles expand.exe's quirk with single-file cabs:
           it writes the content under the cab's own name, so that file is renamed to what was expected. #>
        param([Parameter(Mandatory)][string]$Cab, [Parameter(Mandatory)][string]$Destination,
              [string]$Filter = '*', [string]$ExpectFile)
        $null = New-Item -ItemType Directory -Path $Destination -Force
        $out = & "$env:SystemRoot\System32\expand.exe" $Cab "-F:$Filter" $Destination 2>&1
        if ($LASTEXITCODE -ne 0) { throw "expand.exe could not extract $Cab : $($out -join ' ')" }
        if ($ExpectFile -and -not (Test-Path -LiteralPath (Join-Path $Destination $ExpectFile))) {
            $odd = Join-Path $Destination ([System.IO.Path]::GetFileName($Cab))
            if (Test-Path -LiteralPath $odd) { Move-Item -LiteralPath $odd -Destination (Join-Path $Destination $ExpectFile) -Force }
            else { throw "$ExpectFile was not found in $Cab." }
        }
    }

    # ---- Windows download (Microsoft ESD catalog) ---------------------------------

    function Get-WimWindowsCatalog {
        <# Returns one entry per downloadable ESD: product, build, language, architecture, edition
           group (Consumer/Business) and the editions it contains. #>
        param([Parameter(Mandatory)][string]$Product, [Parameter(Mandatory)][string]$CacheDir, [hashtable]$Sync)
        $url = $script:WindowsCatalogs[$Product]
        if (-not $url) { throw "Unknown product '$Product'. Use one of: $($script:WindowsCatalogs.Keys -join ', ')" }
        $slug = $Product -replace '\W', ''
        $dir = Join-Path $CacheDir 'Catalogs'
        $cab = Get-WimCachedCatalog -Url $url -Path (Join-Path $dir "$slug-products.cab") -Sync $Sync
        $xmlDir = Join-Path $dir $slug
        $xmlPath = Join-Path $xmlDir 'products.xml'
        if (-not (Test-Path -LiteralPath $xmlPath) -or (Get-Item -LiteralPath $xmlPath).LastWriteTime -lt (Get-Item -LiteralPath $cab).LastWriteTime) {
            Expand-WimCab -Cab $cab -Destination $xmlDir -Filter 'products.xml' -ExpectFile 'products.xml'
            (Get-Item -LiteralPath $xmlPath).LastWriteTime = Get-Date
        }
        [xml]$x = Get-Content -LiteralPath $xmlPath -Raw -Encoding UTF8
        $byFile = [ordered]@{}
        foreach ($f in $x.SelectNodes('//File')) {
            $fn = $f.FileName
            if ($fn -notmatch '_(CLIENTCONSUMER|CLIENTBUSINESS)_') { continue }
            $type = if ($Matches[1] -eq 'CLIENTBUSINESS') { 'Business' } else { 'Consumer' }
            if (-not $byFile.Contains($fn)) {
                $byFile[$fn] = [pscustomobject]@{
                    Product      = $Product
                    Build        = ($fn -split '\.')[0..1] -join '.'
                    FileName     = $fn
                    Language     = $f.Language
                    LanguageCode = $f.LanguageCode
                    Architecture = $f.Architecture
                    Type         = $type
                    Editions     = [System.Collections.Generic.List[string]]::new()
                    Size         = [long]$f.Size
                    Sha1         = $f.Sha1
                    Url          = $f.FilePath
                }
            }
            if (-not $byFile[$fn].Editions.Contains($f.Edition)) { $byFile[$fn].Editions.Add($f.Edition) }
        }
        return @($byFile.Values)
    }

    function Find-WimWindowsDownload {
        param([string]$Product = 'Windows 11', [string]$Language = 'en-us', [string]$Architecture = 'x64',
              [string]$Type = 'Business', [Parameter(Mandatory)][string]$CacheDir, [hashtable]$Sync)
        $hit = Get-WimWindowsCatalog -Product $Product -CacheDir $CacheDir -Sync $Sync | Where-Object {
            $_.LanguageCode -eq $Language -and $_.Architecture -eq $Architecture -and $_.Type -eq $Type
        } | Select-Object -First 1
        if (-not $hit) { throw "Microsoft's catalog has no $Product $Type download for $Language / $Architecture." }
        return $hit
    }

    function Expand-WimEsdToMedia {
        <# Turns a Media Creation Tool ESD into a normal Windows media folder:
           image "Windows Setup Media" -> the folder tree, "Windows PE" + "Windows Setup" -> sources\boot.wim,
           the editions -> sources\install.wim (only the chosen ones). #>
        param([Parameter(Mandatory)][string]$EsdPath, [Parameter(Mandatory)][string]$MediaDir,
              [string[]]$Editions, [hashtable]$Sync)
        $images = @(Get-WimImageInfo $EsdPath)
        $setupMedia = $images | Where-Object { $_.Name -match 'Setup Media' } | Select-Object -First 1
        $pe = $images | Where-Object { $_.Name -match 'Windows PE' } | Select-Object -First 1
        $setup = $images | Where-Object { $_.Name -match 'Windows Setup' -and $_.Name -notmatch 'Media' } | Select-Object -First 1
        if (-not ($setupMedia -and $pe -and $setup)) { throw 'This ESD does not have the expected Setup Media, Windows PE and Windows Setup images.' }
        $editionImages = @($images | Where-Object { $_.Index -notin @($setupMedia.Index, $pe.Index, $setup.Index) })
        $keep = @(Select-WimEditions -Images $editionImages -Editions $Editions)

        $null = New-Item -ItemType Directory -Path $MediaDir -Force
        Invoke-WimDism -Arguments ('/Apply-Image /ImageFile:"{0}" /Index:{1} /ApplyDir:"{2}"' -f $EsdPath, $setupMedia.Index, $MediaDir) -Text 'Creating the media folder' -Sync $Sync
        $boot = Join-Path $MediaDir 'sources\boot.wim'
        Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max' -f $EsdPath, $pe.Index, $boot) -Text 'Creating boot.wim (Windows PE)' -Sync $Sync
        Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max /Bootable' -f $EsdPath, $setup.Index, $boot) -Text 'Creating boot.wim (Windows Setup)' -Sync $Sync
        $install = Join-Path $MediaDir 'sources\install.wim'
        foreach ($k in $keep) {
            Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max' -f $EsdPath, $k.Index, $install) -Text "Adding $($k.Name)" -Sync $Sync
        }
        Write-WimLog "Media folder ready with $($keep.Count) edition(s): $(($keep | ForEach-Object Name) -join ', ')" -Level Ok
    }

    function Select-WimEditions {
        <# Picks images by EditionId (Professional), name (Windows 11 Pro) or index. Empty = all. #>
        param([Parameter(Mandatory)][object[]]$Images, [string[]]$Editions)
        $want = @($Editions | Where-Object { $_ } | ForEach-Object { $_.Trim() })
        if ($want.Count -eq 0) { return $Images }
        $keep = @($Images | Where-Object { $_.EditionId -in $want -or $_.Name -in $want -or "$($_.Index)" -in $want })
        foreach ($w in $want) {
            if (-not ($Images | Where-Object { $_.EditionId -eq $w -or $_.Name -eq $w -or "$($_.Index)" -eq $w })) {
                Write-WimLog "Edition '$w' is not in this image - skipped." -Level Warn
            }
        }
        if ($keep.Count -eq 0) {
            throw "None of the chosen editions ($($want -join ', ')) are in this image. It contains: $(($Images | ForEach-Object { "$($_.Name) [$($_.EditionId)]" }) -join ', ')"
        }
        return $keep
    }

    # ---- Windows updates (Microsoft Update Catalog) -------------------------------

    function Get-WimOsRelease {
        <# Maps an image to the product name the Update Catalog uses in its titles. #>
        param([Parameter(Mandatory)]$Info)
        $build = ([version]$Info.Version).Build
        $server = $Info.InstallationType -match 'Server'
        $r = if ($server) {
            switch ($build) {
                17763 { @{ Query = 'Windows Server 2019'; Pattern = 'Windows Server 2019' } }
                20348 { @{ Query = 'Microsoft server operating system version 21H2'; Pattern = 'Microsoft server operating system,? version 21H2' } }
                26100 { @{ Query = 'Microsoft server operating system version 24H2'; Pattern = 'Microsoft server operating system,? version 24H2' } }
            }
        }
        else {
            switch ($build) {
                19045 { @{ Query = 'Windows 10 Version 22H2'; Pattern = 'Windows 10,? [Vv]ersion 22H2' } }
                22621 { @{ Query = 'Windows 11 Version 22H2'; Pattern = 'Windows 11,? [Vv]ersion 22H2' } }
                22631 { @{ Query = 'Windows 11 Version 23H2'; Pattern = 'Windows 11,? [Vv]ersion 23H2' } }
                26100 { @{ Query = 'Windows 11 Version 24H2'; Pattern = 'Windows 11,? [Vv]ersion 24H2' } }
                26200 { @{ Query = 'Windows 11 Version 25H2'; Pattern = 'Windows 11,? [Vv]ersion 25H2' } }
            }
        }
        if (-not $r) { throw "Downloading updates is not supported for Windows build $build. Put the update files in a folder and use that instead." }
        $r.Arch = if ($Info.Architecture -eq 'arm64') { 'arm64' } else { 'x64' }
        return $r
    }

    function Find-WimCatalogUpdate {
        <# Newest non-preview update of a kind for an image. Kind: LCU, SafeOS or Setup. #>
        param([Parameter(Mandatory)][ValidateSet('LCU', 'SafeOS', 'Setup')][string]$Kind, [Parameter(Mandatory)]$Info)
        $rel = Get-WimOsRelease $Info
        $kindText = @{ LCU = 'Cumulative Update'; SafeOS = 'Safe OS Dynamic Update'; Setup = 'Setup Dynamic Update' }[$Kind]
        $query = "$kindText for $($rel.Query) for $($rel.Arch)-based Systems"
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $html = (Invoke-WebRequest -UseBasicParsing -Uri ('https://www.catalog.update.microsoft.com/Search.aspx?q=' + [uri]::EscapeDataString($query))).Content
        $titleRx = '^\d{4}-\d{2} ' + [regex]::Escape($kindText) + ' for ' + $rel.Pattern + ' for ' + $rel.Arch + '-based Systems'
        $found = foreach ($m in [regex]::Matches($html, "id='([0-9a-f-]{36})_link'[^>]*>(.*?)</a>", 'Singleline')) {
            $id = $m.Groups[1].Value
            $title = [System.Net.WebUtility]::HtmlDecode(($m.Groups[2].Value -replace '\s+', ' ').Trim())
            if ($title -notmatch $titleRx -or $title -match 'Preview|\.NET|Dynamic Cumulative') { continue }
            [pscustomobject]@{ Id = $id; Title = $title; Month = $title.Substring(0, 7) }
        }
        $best = $found | Sort-Object Month -Descending | Select-Object -First 1
        if (-not $best) { throw "No $kindText was found in the Microsoft Update Catalog for $($rel.Query) ($($rel.Arch))." }

        $body = @{ updateIDs = "[{`"size`":0,`"languages`":`"`",`"uidInfo`":`"$($best.Id)`",`"updateID`":`"$($best.Id)`"}]" }
        $dlg = (Invoke-WebRequest -UseBasicParsing -Method Post -Uri 'https://www.catalog.update.microsoft.com/DownloadDialog.aspx' -Body $body).Content
        $urls = @([regex]::Matches($dlg, "files\[\d+\]\.url = '([^']+)'") | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
        if (-not $urls) { throw "The Update Catalog returned no download link for $($best.Title)." }
        $best | Add-Member -NotePropertyName Urls -NotePropertyValue $urls
        return $best
    }

    function Save-WimCatalogUpdate {
        <# Downloads every file of an update (a 24H2 cumulative update also brings its checkpoint
           update) into its own folder. The SHA1 is part of each file name. Returns the folder. #>
        param([Parameter(Mandatory)]$Update, [Parameter(Mandatory)][string]$CacheDir, [hashtable]$Sync)
        $kb = if ($Update.Title -match '\((KB\d+)\)') { $Matches[1] } else { $Update.Id }
        $dir = Join-Path $CacheDir "Updates\$kb"
        foreach ($u in $Update.Urls) {
            $file = [System.IO.Path]::GetFileName(([uri]$u).AbsolutePath)
            $sha1 = if ($file -match '_([0-9a-f]{40})\.(msu|cab)$') { $Matches[1] } else { '' }
            $null = Save-WimDownload -Url $u -Path (Join-Path $dir $file) -Hash $sha1 -HashType 'SHA1' -Text "Downloading $kb" -Sync $Sync
        }
        return $dir
    }

    function Get-WimUpdateTarget {
        <# The package to give DISM from a folder: with checkpoint updates the newest KB is the target
           and DISM picks up the checkpoint from the same folder by itself. #>
        param([Parameter(Mandatory)][string]$Folder)
        $files = @(Get-ChildItem -LiteralPath $Folder -File | Where-Object { $_.Extension -in '.msu', '.cab' })
        if ($files.Count -eq 0) { return @() }
        if (@($files | Where-Object Extension -eq '.msu').Count -gt 1) {
            return @($files | Where-Object Extension -eq '.msu' | Sort-Object { if ($_.Name -match 'kb(\d+)') { [int]$Matches[1] } else { 0 } } | Select-Object -Last 1)
        }
        return $files
    }

    # ---- driver packs (Dell, HP, Lenovo catalogs) ---------------------------------

    function Find-WimDriverPack {
        <# Searches the vendors' driver pack catalogs. Query words must all appear in the model name.
           Returns the best pack per model for the given Windows version. #>
        param(
            [Parameter(Mandatory)][string]$Query,
            [ValidateSet('Dell', 'HP', 'Lenovo', 'All')][string]$Vendor = 'All',
            [int]$WindowsVersion = 11,
            [string]$Release = '24H2',
            [Parameter(Mandatory)][string]$CacheDir,
            [hashtable]$Sync
        )
        $words = @($Query -split '\s+' | Where-Object { $_ })
        # Every word must appear as a whole word, so "Gen 4" does not match "Type 21R4".
        $match = { param($name) foreach ($w in $words) { if ($name -notmatch ('(?i)(?<![\w])' + [regex]::Escape($w) + '(?![\w])')) { return $false } }; return $true }
        $dir = Join-Path $CacheDir 'Catalogs'
        $results = [System.Collections.Generic.List[object]]::new()

        if ($Vendor -in 'Dell', 'All') {
            $cab = Get-WimCachedCatalog -Url $script:DriverCatalogs.Dell -Path (Join-Path $dir 'DellDriverPackCatalog.cab') -Sync $Sync
            $xml = Join-Path $dir 'Dell\DriverPackCatalog.xml'
            if (-not (Test-Path -LiteralPath $xml) -or (Get-Item $xml).LastWriteTime -lt (Get-Item $cab).LastWriteTime) {
                Expand-WimCab -Cab $cab -Destination (Join-Path $dir 'Dell') -ExpectFile 'DriverPackCatalog.xml'; (Get-Item $xml).LastWriteTime = Get-Date
            }
            [xml]$d = Get-Content -LiteralPath $xml -Raw
            $base = $d.DriverPackManifest.baseLocation
            foreach ($p in $d.DriverPackManifest.DriverPackage) {
                if ($p.type -ne 'win') { continue }
                $os = @($p.SupportedOperatingSystems.OperatingSystem) | Where-Object { $_.osCode -eq "Windows$WindowsVersion" -and $_.osArch -eq 'x64' }
                if (-not $os) { continue }
                foreach ($m in @($p.SupportedSystems.Brand)) {
                    foreach ($mod in @($m.Model)) {
                        $brandNode = $m.Display
                        $brand = if ($brandNode -is [string]) { $brandNode } elseif ($brandNode) { $brandNode.InnerText } else { '' }
                        $name = "Dell $($brand.Trim()) $($mod.name)" -replace '\s+', ' '
                        $name = $name -replace '^Dell (\w+) \1 ', 'Dell $1 '
                        if (-not (& $match $name)) { continue }
                        $results.Add([pscustomobject]@{
                                Vendor = 'Dell'; Model = $name; Os = "Windows $WindowsVersion"; Date = ([datetime]$p.dateTime).ToString('yyyy-MM-dd')
                                Size = [long]$p.size; Url = "https://$base/$($p.path)"; Hash = $p.hashMD5; HashType = 'MD5'; Id = $p.releaseID
                            })
                    }
                }
            }
        }

        if ($Vendor -in 'HP', 'All') {
            $cab = Get-WimCachedCatalog -Url $script:DriverCatalogs.HP -Path (Join-Path $dir 'HPClientDriverPackCatalog.cab') -Sync $Sync
            $xml = Join-Path $dir 'HP\HPClientDriverPackCatalog.xml'
            if (-not (Test-Path -LiteralPath $xml) -or (Get-Item $xml).LastWriteTime -lt (Get-Item $cab).LastWriteTime) {
                Expand-WimCab -Cab $cab -Destination (Join-Path $dir 'HP') -ExpectFile 'HPClientDriverPackCatalog.xml'; (Get-Item $xml).LastWriteTime = Get-Date
            }
            [xml]$h = Get-Content -LiteralPath $xml -Raw
            $sp = @{}
            foreach ($s in $h.NewDataSet.HPClientDriverPackCatalog.SoftPaqList.SoftPaq) { $sp[$s.Id] = $s }
            $packs = $h.NewDataSet.HPClientDriverPackCatalog.ProductOSDriverPackList.ProductOSDriverPack |
                Where-Object { $_.Architecture -eq '64-bit' -and $_.OSName -like "Windows $WindowsVersion 64-bit*" -and (& $match $_.SystemName) }
            foreach ($g in ($packs | Group-Object SystemName)) {
                # Prefer the pack for the exact release, otherwise the newest release HP has for that model.
                $pick = $g.Group | Where-Object { $_.OSName -like "*, $Release" } | Select-Object -First 1
                if (-not $pick) { $pick = $g.Group | Sort-Object { ($_.OSName -split ', ')[-1] } | Select-Object -Last 1 }
                $s = $sp[$pick.SoftPaqId]
                if (-not $s) { continue }
                $results.Add([pscustomobject]@{
                        Vendor = 'HP'; Model = $g.Name; Os = $pick.OSName; Date = ([datetime]$s.DateReleased).ToString('yyyy-MM-dd')
                        Size = [long]$s.Size; Url = $s.Url; Hash = $s.SHA256; HashType = 'SHA256'; Id = $s.Id
                    })
            }
        }

        if ($Vendor -in 'Lenovo', 'All') {
            $xmlPath = Get-WimCachedCatalog -Url $script:DriverCatalogs.Lenovo -Path (Join-Path $dir 'LenovoCatalogV2.xml') -Sync $Sync
            [xml]$l = Get-Content -LiteralPath $xmlPath -Raw
            foreach ($m in $l.ModelList.Model) {
                $name = "Lenovo $($m.name)"
                if (-not (& $match $name)) { continue }
                $sccm = @($m.SCCM) | Where-Object { $_.os -eq "win$WindowsVersion" }
                if (-not $sccm) { continue }
                $pick = $sccm | Where-Object { $_.version -eq $Release } | Select-Object -First 1
                if (-not $pick) { $pick = $sccm | Sort-Object version | Select-Object -Last 1 }
                $results.Add([pscustomobject]@{
                        Vendor = 'Lenovo'; Model = $name; Os = "Windows $WindowsVersion $($pick.version)"; Date = $pick.date
                        Size = [long]0; Url = $pick.'#text'; Hash = $pick.crc; HashType = 'SHA256'; Id = [System.IO.Path]::GetFileNameWithoutExtension($pick.'#text')
                    })
            }
        }
        # One pack per model: the newest (Dell lists a model once per hardware ID).
        return @($results | Group-Object Vendor, Model | ForEach-Object { $_.Group | Sort-Object Date | Select-Object -Last 1 } | Sort-Object Vendor, Model)
    }

    function Get-WimDriverTarget {
        <# Which Windows version/release to pick driver packs for, from a build number or version. #>
        param([Parameter(Mandatory)][string]$Build)
        $b = [int](($Build -split '\.') | Where-Object { [int]::TryParse($_, [ref]$null) -and [int]$_ -gt 10000 } | Select-Object -First 1)
        $rel = switch ($b) { 19045 { '22H2' } 22621 { '22H2' } 22631 { '23H2' } 26100 { '24H2' } 26200 { '25H2' } default { '24H2' } }
        return @{ Windows = if ($b -ge 22000) { 11 } else { 10 }; Release = $rel }
    }

    function Get-WimDriverPackFolder {
        <# Downloads and extracts a driver pack into the cache. Returns the folder with the drivers. #>
        param([Parameter(Mandatory)]$Pack, [Parameter(Mandatory)][string]$CacheDir, [hashtable]$Sync)
        $root = Join-Path $CacheDir "Drivers\$($Pack.Vendor)\$($Pack.Id)"
        $dest = Join-Path $root 'extracted'
        if ((Test-Path -LiteralPath $dest) -and (Get-ChildItem -LiteralPath $dest -Recurse -Filter *.inf -File -ErrorAction SilentlyContinue | Select-Object -First 1)) {
            Write-WimLog "Using the already extracted $($Pack.Vendor) driver pack for $($Pack.Model)." -Level Ok
            return $dest
        }
        $file = Join-Path $root ([System.IO.Path]::GetFileName(([uri]$Pack.Url).AbsolutePath))
        $null = Save-WimDownload -Url $Pack.Url -Path $file -Hash $Pack.Hash -HashType $Pack.HashType -Text "Downloading drivers for $($Pack.Model)" -Sync $Sync

        Remove-Item -LiteralPath $dest -Recurse -Force -ErrorAction SilentlyContinue
        $null = New-Item -ItemType Directory -Path $dest -Force
        Set-WimProgress -Percent -1 -Text "Extracting drivers for $($Pack.Model)"
        Write-WimLog "Extracting $([System.IO.Path]::GetFileName($file))" -Level Info
        switch ([System.IO.Path]::GetExtension($file).ToLowerInvariant()) {
            '.cab' { Expand-WimCab -Cab $file -Destination $dest }
            '.zip' { Expand-Archive -LiteralPath $file -DestinationPath $dest -Force }
            '.exe' {
                $exeArgs = switch ($Pack.Vendor) {
                    'Dell'   { '/s /e="{0}"' -f $dest }
                    'HP'     { '/s /e /f "{0}"' -f $dest }
                    'Lenovo' { '/VERYSILENT /SUPPRESSMSGBOXES /DIR="{0}" /EXTRACT="YES"' -f $dest }
                }
                $code = Invoke-WimProcess -FilePath $file -Arguments $exeArgs -Sync $Sync -OnLine { param($l) if ($l.Trim()) { Write-WimLog $l -Level Raw } }
                if ($Sync -and $Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
                if ($code -ne 0) { Write-WimLog "The driver pack extractor exited with code $code; checking what it extracted." -Level Info }
            }
            default { throw "Unknown driver pack format: $file" }
        }
        $infs = @(Get-ChildItem -LiteralPath $dest -Recurse -Filter *.inf -File -ErrorAction SilentlyContinue).Count
        if ($infs -eq 0) { throw "The driver pack for $($Pack.Model) was extracted but contains no .inf drivers." }
        Write-WimLog "Driver pack extracted: $infs driver(s)." -Level Ok
        return $dest
    }

    # ---- Autopilot ---------------------------------------------------------------

    function Write-WimAutopilotTools {
        <# Writes a self-contained hardware hash collector (no internet or PowerShell Gallery needed). #>
        param([Parameter(Mandatory)][string]$Folder)
        $null = New-Item -ItemType Directory -Path $Folder -Force
        $ps1 = @'
<#  Collects this PC's Windows Autopilot hardware hash into a CSV you can import in Intune
    (Devices > Enrollment > Windows Autopilot > Devices > Import).
    In OOBE press Shift+F10 and run:  <drive>:\Autopilot\Get-HardwareHash.cmd
    Optional:  Get-HardwareHash.cmd -GroupTag "Sales"
    Written by WinMedia Builder. #>
param([string]$GroupTag)
$ErrorActionPreference = 'Stop'
$serial = (Get-CimInstance -ClassName Win32_BIOS).SerialNumber.Trim()
$dev = Get-CimInstance -Namespace root/cimv2/mdm/dmmap -ClassName MDM_DevDetail_Ext01 -Filter "InstanceID='Ext' AND ParentID='./DevDetail'"
if (-not $dev.DeviceHardwareData) { throw 'Could not read the hardware hash. Run this in Windows or OOBE as administrator - it does not work in WinPE.' }
$header = 'Device Serial Number,Windows Product ID,Hardware Hash'
$row = "$serial,,$($dev.DeviceHardwareData)"
if ($GroupTag) { $header += ',Group Tag'; $row += ",$GroupTag" }
$name = '{0}.csv' -f ($serial -replace '[^\w\-]', '_')
$target = Join-Path $PSScriptRoot $name
try { Set-Content -LiteralPath $target -Value @($header, $row) -Encoding ASCII }
catch { $target = Join-Path $env:TEMP $name; Set-Content -LiteralPath $target -Value @($header, $row) -Encoding ASCII }
Write-Host "Hardware hash saved to $target" -ForegroundColor Green
'@
        $cmd = "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -File `"%~dp0Get-HardwareHash.ps1`" %*`r`npause`r`n"
        $readme = "Windows Autopilot hardware hash`r`n`r`nIn OOBE press Shift+F10 and run Get-HardwareHash.cmd from this folder.`r`nThe CSV is saved next to the script (or in %TEMP% on read-only media).`r`nImport it in Intune: Devices > Enrollment > Windows Autopilot > Devices > Import.`r`n"
        Set-Content -LiteralPath (Join-Path $Folder 'Get-HardwareHash.ps1') -Value $ps1 -Encoding UTF8
        [System.IO.File]::WriteAllText((Join-Path $Folder 'Get-HardwareHash.cmd'), $cmd, [System.Text.Encoding]::ASCII)
        [System.IO.File]::WriteAllText((Join-Path $Folder 'README.txt'), $readme, [System.Text.Encoding]::ASCII)
        Write-WimLog "Autopilot hardware hash tools written to $Folder" -Level Ok
    }

    function Test-WimAutopilotJson {
        param([Parameter(Mandatory)][string]$Path)
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Autopilot profile not found: $Path" }
        try { $j = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json }
        catch { throw "The Autopilot profile is not valid JSON: $Path" }
        if (-not $j.CloudAssignedTenantId -and -not $j.CloudAssignedTenantDomain) {
            throw 'This JSON is not an Autopilot profile (no CloudAssignedTenantId). Export it with Get-AutopilotProfile | ConvertTo-AutopilotConfigurationJSON.'
        }
        return $j
    }

    # ---- customize ---------------------------------------------------------------

    function Complete-WimJob {
        <# Adds every optional job key with its default, so callers can leave out what they do not use. #>
        param([Parameter(Mandatory)][hashtable]$Job)
        $defaults = @{
            Download = $null; CacheRoot = $null; SourcePath = $null; Editions = @(); DriverPaths = @(); DriverPacks = @()
            UpdatePaths = @(); DownloadUpdates = $false; DynamicUpdates = $false; LanguageSources = @(); Languages = @()
            DefaultLanguage = $null; Features = @(); AutopilotJson = $null; AutopilotHashScript = $false
            KeepMediaForUsb = $false; ComputeHash = $false; CleanWorkFolder = $true; SplitSizeMB = 4000
        }
        foreach ($k in $defaults.Keys) { if (-not $Job.ContainsKey($k)) { $Job[$k] = $defaults[$k] } }
        return $Job
    }

    function Test-WimHasCustomization {
        param([Parameter(Mandatory)][hashtable]$Job)
        $Job = Complete-WimJob $Job.Clone()
        foreach ($k in 'Editions', 'DriverPaths', 'DriverPacks', 'UpdatePaths', 'Languages', 'Features') {
            if (@($Job[$k] | Where-Object { $_ }).Count -gt 0) { return $true }
        }
        return [bool]($Job.DownloadUpdates -or $Job.DynamicUpdates -or $Job.AutopilotJson -or $Job.AutopilotHashScript)
    }

    function Add-WimDrivers {
        <# Adds drivers to a mounted image. A vendor pack nearly always has a few drivers that cannot be
           added offline (audio extensions and the like); DISM then reports failure although the rest went
           in. That is a warning, not a reason to stop. #>
        param([Parameter(Mandatory)][string]$MountDir, [Parameter(Mandatory)][string]$Folder, [string]$Label, [hashtable]$Sync)
        $state = @{ Failed = 0; Added = 0 }
        $code = Invoke-WimProcess -FilePath (Get-WimDismPath) -Arguments ('/English /Image:"{0}" /Add-Driver /Driver:"{1}" /Recurse' -f $MountDir, $Folder) -Sync $Sync -OnLine {
            param($line)
            if ($line -match 'Installing (\d+) of (\d+)') {
                Set-WimProgress -Percent ((([double]$Matches[1]) / [double]$Matches[2]) * 100) -Text "Adding drivers to $Label"
                if ($line -match 'Error') { $state.Failed++; Write-WimLog $line -Level Warn } else { $state.Added++ }
            }
            elseif ($line.Trim() -and $line -notmatch '^\[[\s=%.]*\]$|^Deployment Image|^Version:|^Image Version|^Searching|^Found \d+') { Write-WimLog $line -Level Raw }
        }
        if ($Sync -and $Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
        if ($code -ne 0 -and $state.Added -eq 0) { throw "No drivers could be added from $Folder (DISM exit code $code)." }
        $msg = "$($state.Added) driver(s) added to $Label"
        if ($state.Failed) { Write-WimLog "$msg; $($state.Failed) could not be added offline and were skipped (see above)." -Level Warn }
        else { Write-WimLog "$msg." -Level Ok }
    }

    function New-WimBootDriverSet {
        <# The installer (boot.wim) only needs drivers to reach the disk, the network and the keyboard.
           Copies just those driver folders to one place; returns it, or $null if there are none. #>
        param([Parameter(Mandatory)][string[]]$Folders, [Parameter(Mandatory)][string]$Destination)
        $classes = 'SCSIAdapter', 'HDC', 'Net', 'HIDClass', 'Keyboard', 'Mouse', 'USB'
        Remove-Item -LiteralPath $Destination -Recurse -Force -ErrorAction SilentlyContinue
        $n = 0
        $seen = @{}
        foreach ($f in $Folders) {
            foreach ($inf in (Get-ChildItem -LiteralPath $f -Recurse -Filter *.inf -File -ErrorAction SilentlyContinue)) {
                $head = (Get-Content -LiteralPath $inf.FullName -TotalCount 80 -ErrorAction SilentlyContinue) -join "`n"
                if ($head -notmatch '(?im)^\s*Class\s*=\s*"?([A-Za-z]+)') { continue }
                if ($Matches[1] -notin $classes -or $seen.ContainsKey($inf.DirectoryName)) { continue }
                $seen[$inf.DirectoryName] = $true
                $n++
                Copy-Item -LiteralPath $inf.DirectoryName -Destination (Join-Path $Destination "$n") -Recurse -Force
            }
        }
        if ($n -eq 0) { return $null }
        Write-WimLog "$n storage, network and input driver(s) selected for the installer (boot.wim)." -Level Info
        return $Destination
    }

    function Invoke-WimCustomizeImage {
        <# Applies the chosen customizations to a writable install.wim (and the media folder, if any):
           editions -> drivers -> languages + features -> updates (+ WinRE / Setup) -> Autopilot.
           Each image is mounted once; anything still mounted is discarded on error or Cancel. #>
        param(
            [Parameter(Mandatory)][string]$WimPath,
            [string]$MediaDir,
            [Parameter(Mandatory)][string]$WorkDir,
            [Parameter(Mandatory)][string]$CacheDir,
            [string]$ExtraOutputDir,
            [Parameter(Mandatory)][hashtable]$Job,
            [hashtable]$Sync
        )
        function Assert-NotCancelled { if ($Sync -and $Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') } }

        Set-WimProgress -Percent -1 -Text 'Reading the image'
        $info = @(Get-WimImageInfo $WimPath)

        # 1. Editions ------------------------------------------------------------------
        $keep = @(Select-WimEditions -Images $info -Editions @($Job.Editions))
        if ($keep.Count -lt $info.Count) {
            Write-WimLog "Keeping $($keep.Count) of $($info.Count) editions: $(($keep | ForEach-Object Name) -join ', ')" -Level Info
            $new = "$WimPath.editions.wim"
            Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue
            foreach ($k in $keep) {
                Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max' -f $WimPath, $k.Index, $new) -Text "Keeping $($k.Name)" -Sync $Sync
            }
            Remove-Item -LiteralPath $WimPath -Force
            Move-Item -LiteralPath $new -Destination $WimPath
            $info = @(Get-WimImageInfo $WimPath)
            Write-WimLog "install.wim now has $($info.Count) edition(s), $(Format-WimSize (Get-Item -LiteralPath $WimPath).Length)." -Level Ok
        }
        Assert-NotCancelled
        $first = $info[0]
        Write-WimLog "Image: $($first.Name), version $($first.Version), $($first.Architecture)" -Level Info

        # 2. Gather everything that needs downloading before any image is mounted ---------
        $driverDirs = [System.Collections.Generic.List[string]]::new()
        foreach ($p in @($Job.DriverPaths | Where-Object { $_ })) {
            if (-not (Test-Path -LiteralPath $p -PathType Container)) { throw "Driver folder not found: $p" }
            $driverDirs.Add($p)
        }
        foreach ($pk in @($Job.DriverPacks | Where-Object { $_ })) {
            $driverDirs.Add((Get-WimDriverPackFolder -Pack $pk -CacheDir $CacheDir -Sync $Sync))
            Assert-NotCancelled
        }

        $installUpdates = [System.Collections.Generic.List[object]]::new()
        $safeOsUpdates = [System.Collections.Generic.List[object]]::new()
        $setupUpdates = [System.Collections.Generic.List[object]]::new()
        foreach ($p in @($Job.UpdatePaths | Where-Object { $_ })) {
            if (-not (Test-Path -LiteralPath $p -PathType Container)) { throw "Update folder not found: $p" }
            # Convention: <folder>\SafeOS -> WinRE, <folder>\Setup -> the setup files, the rest -> Windows.
            foreach ($f in (Get-WimUpdateTarget $p)) { $installUpdates.Add($f.FullName) }
            if (Test-Path -LiteralPath (Join-Path $p 'SafeOS')) { foreach ($f in (Get-WimUpdateTarget (Join-Path $p 'SafeOS'))) { $safeOsUpdates.Add($f.FullName) } }
            if (Test-Path -LiteralPath (Join-Path $p 'Setup')) { foreach ($f in (Get-WimUpdateTarget (Join-Path $p 'Setup'))) { $setupUpdates.Add($f.FullName) } }
        }
        if ($Job.DownloadUpdates) {
            Set-WimProgress -Percent -1 -Text 'Looking up the latest cumulative update'
            $u = Find-WimCatalogUpdate -Kind LCU -Info $first
            Write-WimLog "Latest cumulative update: $($u.Title)" -Level Info
            foreach ($f in (Get-WimUpdateTarget (Save-WimCatalogUpdate -Update $u -CacheDir $CacheDir -Sync $Sync))) { $installUpdates.Add($f.FullName) }
        }
        if ($Job.DynamicUpdates) {
            foreach ($kind in 'SafeOS', 'Setup') {
                Set-WimProgress -Percent -1 -Text "Looking up the latest $kind dynamic update"
                try { $u = Find-WimCatalogUpdate -Kind $kind -Info $first }
                catch { Write-WimLog $_.Exception.Message -Level Warn; continue }
                Write-WimLog "Latest $kind dynamic update: $($u.Title)" -Level Info
                $files = Get-WimUpdateTarget (Save-WimCatalogUpdate -Update $u -CacheDir $CacheDir -Sync $Sync)
                foreach ($f in $files) { if ($kind -eq 'SafeOS') { $safeOsUpdates.Add($f.FullName) } else { $setupUpdates.Add($f.FullName) } }
            }
        }
        Assert-NotCancelled

        # Keep the case as given (da-DK): file searches ignore case, capability names are written as da-DK.
        $languages = @($Job.Languages | Where-Object { $_ } | ForEach-Object { $_.Trim() })
        $features = @($Job.Features | Where-Object { $_ } | ForEach-Object { $_.Trim() })
        $langRoots = [System.Collections.Generic.List[string]]::new()
        $mountedIsos = [System.Collections.Generic.List[string]]::new()
        $mountDir = Join-Path $WorkDir 'mount'
        $reDir = Join-Path $WorkDir 'mount-winre'
        $mounted = $null
        $reMounted = $null
        $serviced = $false

        try {
            foreach ($s in @($Job.LanguageSources | Where-Object { $_ })) {
                if ([System.IO.Path]::GetExtension($s) -eq '.iso') {
                    $m = Mount-WimIsoReadOnly $s
                    $mountedIsos.Add($s)
                    $langRoots.Add($m.Root)
                    Write-WimLog "Language/feature ISO mounted read-only at $($m.Root)" -Level Info
                }
                elseif (Test-Path -LiteralPath $s -PathType Container) { $langRoots.Add($s) }
                else { throw "Language/feature source not found: $s" }
            }
            $lpCabs = @{}
            $capSources = [System.Collections.Generic.List[string]]::new()
            foreach ($lang in $languages) {
                if ($langRoots.Count -eq 0) { throw 'Adding languages needs the "Languages and Optional Features" ISO (or a folder with its files).' }
                $cab = $langRoots | ForEach-Object {
                    Get-ChildItem -LiteralPath $_ -Recurse -File -Filter "*Language-Pack_$($first.Architecture)_$lang.cab" -ErrorAction SilentlyContinue
                } | Select-Object -First 1
                if (-not $cab) { throw "No language pack for '$lang' ($($first.Architecture)) was found in $($langRoots -join ', ')." }
                $lpCabs[$lang] = $cab.FullName
                if (-not $capSources.Contains($cab.DirectoryName)) { $capSources.Add($cab.DirectoryName) }
            }
            foreach ($r in $langRoots) {
                $lof = Get-ChildItem -LiteralPath $r -Recurse -Directory -Filter 'metadata' -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($lof -and -not $capSources.Contains($lof.Parent.FullName)) { $capSources.Add($lof.Parent.FullName) }
            }
            $sourceArgs = ($capSources | ForEach-Object { '/Source:"{0}"' -f $_ }) -join ' '

            # Setup dynamic update: refreshes the setup program on the media.
            if ($setupUpdates.Count -and $MediaDir) {
                foreach ($f in $setupUpdates) {
                    Write-WimLog "Applying Setup dynamic update $([System.IO.Path]::GetFileName($f)) to the media" -Level Info
                    Expand-WimCab -Cab $f -Destination (Join-Path $MediaDir 'sources')
                }
            }

            $needMount = $driverDirs.Count -or $languages.Count -or $features.Count -or $installUpdates.Count -or $safeOsUpdates.Count -or $Job.AutopilotJson
            $winre = $null
            if ($Job.AutopilotJson) { $null = Test-WimAutopilotJson $Job.AutopilotJson }

            if ($needMount) {
                $i = 0
                foreach ($im in $info) {
                    $i++
                    $label = "$($im.Name) ($i of $($info.Count))"
                    Remove-Item -LiteralPath $mountDir -Recurse -Force -ErrorAction SilentlyContinue
                    $null = New-Item -ItemType Directory -Path $mountDir -Force
                    Invoke-WimDism -Arguments ('/Mount-Image /ImageFile:"{0}" /Index:{1} /MountDir:"{2}"' -f $WimPath, $im.Index, $mountDir) -Text "Mounting $label" -Sync $Sync
                    $mounted = $mountDir

                    foreach ($d in $driverDirs) { Add-WimDrivers -MountDir $mountDir -Folder $d -Label $label -Sync $Sync }
                    foreach ($lang in $languages) {
                        Invoke-WimDism -Arguments ('/Image:"{0}" /Add-Package /PackagePath:"{1}"' -f $mountDir, $lpCabs[$lang]) -Text "Adding language $lang to $label" -Sync $Sync
                        foreach ($cap in $script:LanguageCapabilities) {
                            $code = Invoke-WimDism -Arguments ('/Image:"{0}" /Add-Capability /CapabilityName:Language.{1}~~~{2}~0.0.1.0 {3} /LimitAccess' -f $mountDir, $cap, $lang, $sourceArgs) -Text "Adding $cap for $lang" -Sync $Sync -NoThrow
                            if ($code -ne 0) { Write-WimLog "Language.$cap is not available for $lang - skipped." -Level Warn }
                        }
                    }
                    # Features on Demand (capabilities) go in before the update, as Microsoft documents.
                    foreach ($feat in @($features | Where-Object { $_ -match '~' })) {
                        Invoke-WimDism -Arguments ('/Image:"{0}" /Add-Capability /CapabilityName:{1} {2} /LimitAccess' -f $mountDir, $feat, $sourceArgs) -Text "Adding $feat to $label" -Sync $Sync
                    }
                    foreach ($u in $installUpdates) {
                        Invoke-WimDism -Arguments ('/Image:"{0}" /Add-Package /PackagePath:"{1}"' -f $mountDir, $u) -Text "Installing $([System.IO.Path]::GetFileName($u)) in $label (this takes a while)" -Sync $Sync
                    }
                    if (@($installUpdates).Count) {
                        # Superseded components stay in WinSxS after an LCU - remove them so the
                        # image (and the number of .swm parts) does not balloon.
                        $rc = Invoke-WimDism -Arguments ('/Image:"{0}" /Cleanup-Image /StartComponentCleanup /ResetBase' -f $mountDir) -Text "Cleaning up superseded components in $label (this takes a while)" -Sync $Sync -NoThrow
                        if ($rc -ne 0) { Write-WimLog "Component cleanup in $label returned $rc - continuing (the image is just larger)." -Level Warn }
                    }

                    # Optional features (NetFx3 etc.) are enabled after the update and cleanup:
                    # enabling them first leaves them 'Enable Pending', which blocks /ResetBase.
                    foreach ($feat in @($features | Where-Object { $_ -notmatch '~' })) {
                        if ($feat -eq 'NetFx3' -and $MediaDir -and (Test-Path -LiteralPath (Join-Path $MediaDir 'sources\sxs'))) {
                            Invoke-WimDism -Arguments ('/Image:"{0}" /Enable-Feature /FeatureName:NetFx3 /All /LimitAccess /Source:"{1}"' -f $mountDir, (Join-Path $MediaDir 'sources\sxs')) -Text "Enabling .NET Framework 3.5 in $label" -Sync $Sync
                        }
                        else {
                            Invoke-WimDism -Arguments ('/Image:"{0}" /Enable-Feature /FeatureName:{1} /All' -f $mountDir, $feat) -Text "Enabling $feat in $label" -Sync $Sync
                        }
                    }

                    # Safe OS dynamic update goes into the recovery environment (WinRE) inside the image.
                    if ($safeOsUpdates.Count) {
                        $reInImage = Join-Path $mountDir 'Windows\System32\Recovery\winre.wim'
                        if (-not $winre -and (Test-Path -LiteralPath $reInImage)) {
                            $winre = Join-Path $WorkDir 'winre.wim'
                            Copy-Item -LiteralPath $reInImage -Destination $winre -Force
                            (Get-Item -LiteralPath $winre -Force).Attributes = 'Normal'
                            Remove-Item -LiteralPath $reDir -Recurse -Force -ErrorAction SilentlyContinue
                            $null = New-Item -ItemType Directory -Path $reDir -Force
                            Invoke-WimDism -Arguments ('/Mount-Image /ImageFile:"{0}" /Index:1 /MountDir:"{1}"' -f $winre, $reDir) -Text 'Mounting WinRE' -Sync $Sync
                            $reMounted = $reDir
                            foreach ($u in $safeOsUpdates) {
                                Invoke-WimDism -Arguments ('/Image:"{0}" /Add-Package /PackagePath:"{1}"' -f $reDir, $u) -Text 'Updating WinRE (Safe OS)' -Sync $Sync
                            }
                            Invoke-WimDism -Arguments ('/Image:"{0}" /Cleanup-Image /StartComponentCleanup /ResetBase' -f $reDir) -Text 'Cleaning up WinRE' -Sync $Sync -NoThrow | Out-Null
                            Invoke-WimDism -Arguments ('/Unmount-Image /MountDir:"{0}" /Commit' -f $reDir) -Text 'Saving WinRE' -Sync $Sync
                            $reMounted = $null
                            $reSmall = Join-Path $WorkDir 'winre-new.wim'
                            Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:1 /DestinationImageFile:"{1}" /Compress:max' -f $winre, $reSmall) -Text 'Compacting WinRE' -Sync $Sync
                            Move-Item -LiteralPath $reSmall -Destination $winre -Force
                        }
                        if ($winre) {
                            (Get-Item -LiteralPath $reInImage -Force).Attributes = 'Normal'
                            Copy-Item -LiteralPath $winre -Destination $reInImage -Force
                            (Get-Item -LiteralPath $reInImage -Force).Attributes = 'Hidden, System'
                        }
                    }

                    if ($Job.DefaultLanguage) {
                        Invoke-WimDism -Arguments ('/Image:"{0}" /Set-AllIntl:{1}' -f $mountDir, $Job.DefaultLanguage) -Text "Setting default language $($Job.DefaultLanguage)" -Sync $Sync
                    }
                    if ($Job.AutopilotJson) {
                        $ap = Join-Path $mountDir 'Windows\Provisioning\Autopilot'
                        $null = New-Item -ItemType Directory -Path $ap -Force
                        Copy-Item -LiteralPath $Job.AutopilotJson -Destination (Join-Path $ap 'AutopilotConfigurationFile.json') -Force
                        Write-WimLog "Autopilot profile added to $label" -Level Ok
                    }

                    Invoke-WimDism -Arguments ('/Unmount-Image /MountDir:"{0}" /Commit' -f $mountDir) -Text "Saving $label" -Sync $Sync
                    $mounted = $null
                    $serviced = $true
                    Write-WimLog "$label customized." -Level Ok
                }
            }

            # Storage and network drivers also go into the installer itself (boot.wim), so Setup can see the disk.
            $bootDrivers = if ($driverDirs.Count -and $MediaDir) { New-WimBootDriverSet -Folders @($driverDirs) -Destination (Join-Path $WorkDir 'boot-drivers') } else { $null }
            if ($bootDrivers) {
                $boot = Join-Path $MediaDir 'sources\boot.wim'
                foreach ($bi in @(Get-WindowsImage -ImagePath $boot)) {
                    Remove-Item -LiteralPath $mountDir -Recurse -Force -ErrorAction SilentlyContinue
                    $null = New-Item -ItemType Directory -Path $mountDir -Force
                    Invoke-WimDism -Arguments ('/Mount-Image /ImageFile:"{0}" /Index:{1} /MountDir:"{2}"' -f $boot, $bi.ImageIndex, $mountDir) -Text "Mounting boot.wim index $($bi.ImageIndex)" -Sync $Sync
                    $mounted = $mountDir
                    Add-WimDrivers -MountDir $mountDir -Folder $bootDrivers -Label "boot.wim index $($bi.ImageIndex)" -Sync $Sync
                    Invoke-WimDism -Arguments ('/Unmount-Image /MountDir:"{0}" /Commit' -f $mountDir) -Text 'Saving boot.wim' -Sync $Sync
                    $mounted = $null
                }
            }
        }
        finally {
            # Never leave an image mounted: discard whatever is still open (error or Cancel).
            foreach ($dir in @($reMounted, $mounted)) {
                if ($dir) {
                    Write-WimLog "Discarding the mounted image at $dir" -Level Warn
                    $null = Invoke-WimProcess -FilePath (Get-WimDismPath) -Arguments ('/English /Unmount-Image /MountDir:"{0}" /Discard' -f $dir)
                }
            }
            foreach ($iso in $mountedIsos) { Dismount-DiskImage -ImagePath $iso -ErrorAction SilentlyContinue | Out-Null }
        }

        # Servicing leaves unused data in the WIM; exporting every image to a fresh file drops it.
        if ($serviced) {
            $new = "$WimPath.compact.wim"
            Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue
            foreach ($im in $info) {
                Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max' -f $WimPath, $im.Index, $new) -Text "Compacting $($im.Name)" -Sync $Sync
            }
            Remove-Item -LiteralPath $WimPath -Force
            Move-Item -LiteralPath $new -Destination $WimPath
            Write-WimLog "Customized install.wim: $(Format-WimSize (Get-Item -LiteralPath $WimPath).Length)" -Level Ok
        }

        if ($Job.AutopilotHashScript) {
            $folder = if ($MediaDir) { Join-Path $MediaDir 'Autopilot' } else { Join-Path $ExtraOutputDir 'Autopilot' }
            Write-WimAutopilotTools -Folder $folder
        }
    }

    function Invoke-WimSplitJob {
        <# The main pipeline. Steps (indexes match $StepsSplit):
           0 validate  1 get media  2 locate image  3 customize  4 split  5 rebuild ISO  6 verify.
           Sources: a Windows ISO, a bare install.wim/.esd, or a download from Microsoft ($Job.Download). #>
        [CmdletBinding()]
        param([Parameter(Mandatory)][hashtable]$Job, [Parameter(Mandatory)][hashtable]$Sync)

        $mountedIso = $null
        $workDir    = $null
        # MediaRoot is what a follow-on USB write should copy from - the extracted tree if it
        # survives cleanup, otherwise the rebuilt ISO.
        $result     = @{ Success = $false; Message = ''; OutputPath = ''; MediaRoot = '' }

        function Assert-NotCancelled {
            if ($Sync.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user.') }
        }

        try {
            $null = Complete-WimJob $Job
            $workRoot   = Resolve-WimFullPath $Job.WorkRoot
            $outputRoot = Resolve-WimFullPath $Job.OutputRoot
            $cacheDir   = if ($Job.CacheRoot) { Resolve-WimFullPath $Job.CacheRoot } else { Join-Path $workRoot 'Cache' }
            $download   = $Job.Download
            $customize  = Test-WimHasCustomization $Job

            if ($download) {
                $source = $null
                $ext = '.esd-download'
                $baseName = ('{0}_{1}_{2}_{3}_{4}' -f ($download.Product -replace '\s', ''), $download.Build, $download.Type, $download.Architecture, $download.LanguageCode)
            }
            else {
                $source   = Resolve-WimFullPath $Job.SourcePath
                $ext      = [System.IO.Path]::GetExtension($source).ToLowerInvariant()
                $baseName = [System.IO.Path]::GetFileNameWithoutExtension($source)
            }
            $isMedia = $ext -in '.iso', '.esd-download'
            # oscdimg's -bootdata argument is fragile around spaces; keep the scratch path space-free.
            $safeName = ($baseName -replace '[^\w\-]', '_')

            # === Step 0: validate ===============================================
            Set-WimStep 0 Running
            Set-WimProgress -Percent -1 -Text 'Validating environment'

            Write-WimLog "$($script:AppName) $($script:AppVersion) - run started." -Level Info
            if ($download) {
                Write-WimLog "Source     : download $($download.Product) $($download.Build) $($download.Type), $($download.LanguageCode), $($download.Architecture) ($(Format-WimSize $download.Size))" -Level Info
            }
            else { Write-WimLog "Source     : $source" -Level Info }
            Write-WimLog "Work root  : $workRoot" -Level Info
            Write-WimLog "Output root: $outputRoot" -Level Info
            Write-WimLog "Split size : $($Job.SplitSizeMB) MB" -Level Info
            if ($customize) { Write-WimLog "Customize  : $((Get-WimJobSummary $Job) -join '; ')" -Level Info }

            if ($download) {
                $sourceBytes = [long]$download.Size
            }
            else {
                if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "Source not found: $source" }
                if ($ext -notin '.iso', '.wim', '.esd') { throw "Unsupported source type '$ext'. Use .iso, .wim or .esd." }
                $sourceBytes = (Get-Item -LiteralPath $source).Length

                # Hard guard: never let output or work land in the source folder.
                $sourceDir = [System.IO.Path]::GetDirectoryName($source).TrimEnd('\')
                foreach ($p in @{ n = 'Output folder'; v = $outputRoot }, @{ n = 'Work folder'; v = $workRoot }) {
                    if ($p.v.TrimEnd('\').Equals($sourceDir, [StringComparison]::OrdinalIgnoreCase)) {
                        throw "$($p.n) must not be the same folder as the source file. The source must stay untouched."
                    }
                }
            }
            Write-WimLog "Source size: $(Format-WimSize $sourceBytes)" -Level Info

            # Work and Output usually land on the same volume, so requirements must be summed
            # per volume - checking them independently understates the need by ~2x.
            $workFactor = if ($download) { 2.4 } elseif ($isMedia -or $customize) { 1.3 } else { 0 }
            if ($customize -and @($Job.DriverPacks).Count) { $workFactor += 0.5 }
            if ($Job.DownloadUpdates) { $workFactor += 1.5 }
            $folders = @()
            if ($workFactor -gt 0) { $folders += @{ n = 'Work'; v = $workRoot; f = $workFactor } }
            $folders += @{ n = 'Output'; v = $outputRoot; f = 1.15 }

            $volumeNeeds = @{}
            foreach ($p in $folders) {
                $null = New-Item -ItemType Directory -Path $p.v -Force
                if (Test-WimSyncedPath $p.v) {
                    Write-WimLog "$($p.n) folder is inside a cloud-synced location - multi-GB files will be uploaded. Consider a local path." -Level Warn
                }
                $root = [System.IO.Path]::GetPathRoot((Resolve-WimFullPath $p.v)).ToUpperInvariant()
                if (-not $volumeNeeds.ContainsKey($root)) { $volumeNeeds[$root] = @{ Bytes = [long]0; Names = @() } }
                $volumeNeeds[$root].Bytes += [long]($sourceBytes * $p.f)
                $volumeNeeds[$root].Names += $p.n
            }

            foreach ($root in $volumeNeeds.Keys) {
                $needed = $volumeNeeds[$root].Bytes
                $who    = $volumeNeeds[$root].Names -join ' + '
                $free   = Get-WimFreeSpaceBytes $root
                if ($free -lt 0) { continue }
                Write-WimLog "$root free: $(Format-WimSize $free) - need ~$(Format-WimSize $needed) for $who" -Level Info
                if ($free -lt $needed) {
                    throw "Not enough free space on $root. Need ~$(Format-WimSize $needed) for $who, have $(Format-WimSize $free)."
                }
            }

            if ($isMedia -or $customize) {
                if (-not (Test-WimElevated)) { throw 'Administrator rights are required (mounting and servicing images). Restart elevated.' }
            }
            if ($isMedia) {
                $script:OscdimgPath = Get-WimOscdimgPath
                if (-not $script:OscdimgPath) {
                    throw "oscdimg.exe not found. Install the Windows ADK Deployment Tools (use the ADK button), then retry."
                }
                Write-WimLog "oscdimg    : $($script:OscdimgPath)" -Level Info
            }
            if ($customize) { Write-WimLog "DISM       : $(Get-WimDismPath)" -Level Info }
            if ($Job.AutopilotJson) { $null = Test-WimAutopilotJson $Job.AutopilotJson }

            Set-WimStep 0 Done
            Assert-NotCancelled

            # === Step 1: get the media ==========================================
            $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
            $isoLabel = $null
            if ($isMedia -or $customize) {
                $workDir = Join-Path $workRoot "$safeName`_$stamp"
                $null = New-Item -ItemType Directory -Path $workDir -Force
            }
            $mediaDir = if ($isMedia) { Join-Path $workDir 'media' } else { $null }

            if ($download) {
                Set-WimStep 1 Running
                $esd = Join-Path $cacheDir "Windows\$($download.FileName)"
                $null = Save-WimDownload -Url $download.Url -Path $esd -Hash $download.Sha1 -HashType 'SHA1' -Text "Downloading $($download.Product)" -Sync $Sync
                Assert-NotCancelled
                Expand-WimEsdToMedia -EsdPath $esd -MediaDir $mediaDir -Editions @($Job.Editions) -Sync $Sync
                $isoLabel = ('{0}_{1}_{2}' -f ($download.Product -replace '\s', ''), $download.Architecture, $download.LanguageCode).ToUpperInvariant()
                Set-WimStep 1 Done
            }
            elseif ($ext -eq '.iso') {
                Set-WimStep 1 Running
                Set-WimProgress -Percent 0 -Text 'Mounting ISO'
                $null = New-Item -ItemType Directory -Path $mediaDir -Force

                # ReadOnly is explicit belt-and-braces: the source ISO is never written to.
                $m = Mount-WimIsoReadOnly $source
                $mountedIso = $source
                $drive = $m.Root.TrimEnd('\')
                $isoLabel = $m.Label
                Write-WimLog "ISO mounted read-only at $drive (label: '$isoLabel')" -Level Ok

                Set-WimProgress -Percent 0 -Text 'Counting source files'
                $totalFiles = @(Get-ChildItem -LiteralPath "$drive\" -Recurse -File -Force -ErrorAction SilentlyContinue).Count
                Write-WimLog "Copying $totalFiles files to $mediaDir" -Level Info

                # Hashtable so the callback (which runs in its own scope) can mutate the counter.
                $counter = @{ Done = 0 }
                # NOT "{0}\" - a trailing backslash inside quotes escapes the quote under CRT argv
                # parsing and robocopy sees a malformed source. A drive root cannot contain a space.
                $rcArgs = '{0}\ "{1}" /E /COPY:DAT /DCOPY:T /R:2 /W:2 /NP /NJH /NJS /NDL /BYTES' -f $drive, $mediaDir
                $rc = Invoke-WimProcess -FilePath "$env:SystemRoot\System32\robocopy.exe" -Arguments $rcArgs -Sync $Sync -OnLine {
                    param($line)
                    $counter.Done++
                    if ($totalFiles -gt 0) {
                        $n = [Math]::Min($counter.Done, $totalFiles)
                        Set-WimProgress -Percent (($n / $totalFiles) * 100) -Text "Extracting: $n / $totalFiles files"
                    }
                }

                Assert-NotCancelled
                # Robocopy: 0-7 are success / informational, >=8 means at least one copy failed.
                if ($rc -ge 8) { throw "robocopy failed with exit code $rc." }
                Write-WimLog "Extraction complete (robocopy exit $rc)." -Level Ok

                Dismount-DiskImage -ImagePath $source | Out-Null
                $mountedIso = $null
                Write-WimLog 'ISO dismounted.' -Level Info

                # Files copied off an ISO carry the read-only attribute; clear it so DISM/oscdimg can work.
                $null = Invoke-WimProcess -FilePath "$env:SystemRoot\System32\attrib.exe" -Arguments "-R `"$mediaDir\*`" /S /D" -Sync $Sync
                Set-WimStep 1 Done
            }
            else {
                Set-WimStep 1 Skipped 'not an ISO'
                Write-WimLog 'Source is a bare image file - no extraction needed.' -Level Info
            }
            Assert-NotCancelled

            # === Step 2: locate image ==========================================
            Set-WimStep 2 Running
            Set-WimProgress -Percent -1 -Text 'Locating Windows image'

            if ($isMedia) {
                $sourcesDir = Join-Path $mediaDir 'sources'
                $wimPath = Join-Path $sourcesDir 'install.wim'
                $esdPath = Join-Path $sourcesDir 'install.esd'

                if (-not (Test-Path -LiteralPath $wimPath)) {
                    if (-not (Test-Path -LiteralPath $esdPath)) {
                        throw "Neither sources\install.wim nor sources\install.esd was found in the media."
                    }
                    Write-WimLog 'Found install.esd instead of install.wim. Exporting to WIM (this is slow).' -Level Warn
                    $keep = @(Select-WimEditions -Images @(Get-WimImageInfo $esdPath) -Editions @($Job.Editions))
                    foreach ($im in $keep) {
                        Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max' -f $esdPath, $im.Index, $wimPath) -Text "Exporting $($im.Name)" -Sync $Sync
                    }
                    Remove-Item -LiteralPath $esdPath -Force
                    Write-WimLog 'ESD converted to WIM and the ESD removed from the working copy.' -Level Ok
                }
            }
            elseif ($customize) {
                # Never service the source: work on a copy (an ESD becomes a WIM on the way).
                $wimPath = Join-Path $workDir 'install.wim'
                if ($ext -eq '.esd') {
                    $keep = @(Select-WimEditions -Images @(Get-WimImageInfo $source) -Editions @($Job.Editions))
                    foreach ($im in $keep) {
                        Invoke-WimDism -Arguments ('/Export-Image /SourceImageFile:"{0}" /SourceIndex:{1} /DestinationImageFile:"{2}" /Compress:max' -f $source, $im.Index, $wimPath) -Text "Exporting $($im.Name)" -Sync $Sync
                    }
                }
                else {
                    Set-WimProgress -Percent -1 -Text 'Copying the image to the work folder'
                    Copy-Item -LiteralPath $source -Destination $wimPath -Force
                    (Get-Item -LiteralPath $wimPath).IsReadOnly = $false
                }
            }
            else {
                $wimPath = $source
            }

            Write-WimLog "Image: $wimPath ($(Format-WimSize (Get-Item -LiteralPath $wimPath).Length))" -Level Info
            try {
                foreach ($im in (Get-WindowsImage -ImagePath $wimPath)) {
                    Write-WimLog ("  index {0}: {1}" -f $im.ImageIndex, $im.ImageName) -Level Raw
                }
            }
            catch { Write-WimLog "Could not enumerate image indexes: $($_.Exception.Message)" -Level Warn }

            Set-WimStep 2 Done
            Assert-NotCancelled

            # === Step 3: customize ==============================================
            $bareOut = if (-not $isMedia) { Join-Path $outputRoot "$baseName`_$stamp" } else { $null }
            if ($customize) {
                Set-WimStep 3 Running
                if ($bareOut) { $null = New-Item -ItemType Directory -Path $bareOut -Force }
                Invoke-WimCustomizeImage -WimPath $wimPath -MediaDir $mediaDir -WorkDir $workDir -CacheDir $cacheDir `
                    -ExtraOutputDir $bareOut -Job $Job -Sync $Sync
                Set-WimStep 3 Done
            }
            else {
                Set-WimStep 3 Skipped 'nothing chosen'
            }
            Assert-NotCancelled

            # === Step 4: split =================================================
            $wimBytes = (Get-Item -LiteralPath $wimPath).Length
            $limit    = [long]$Job.SplitSizeMB * 1MB
            $swmFiles = @()
            $changed  = $customize -or $download

            if ($wimBytes -le $limit) {
                if (-not $changed) {
                    Set-WimStep 4 Skipped 'already under the size limit'
                    Write-WimLog "Image is already $(Format-WimSize $wimBytes), under the $($Job.SplitSizeMB) MB limit. No split needed - this media already works on FAT32." -Level Ok
                    Set-WimStep 5 Skipped
                    Set-WimStep 6 Skipped
                    $result.Success = $true
                    # MediaRoot deliberately left empty: nothing was produced, so a chained USB
                    # write must not fire and must never fall back to a previous run's path.
                    $result.Message = "No action needed. The image is already FAT32-compatible ($(Format-WimSize $wimBytes))."
                    return $result
                }
                Set-WimStep 4 Skipped "$(Format-WimSize $wimBytes) - fits on FAT32"
                Write-WimLog "install.wim is $(Format-WimSize $wimBytes), under the limit - no split needed." -Level Ok
            }
            else {
                Set-WimStep 4 Running
                Set-WimProgress -Percent 0 -Text 'Splitting image'

                $swmDir = if ($isMedia) { $sourcesDir } else { $bareOut }
                $null = New-Item -ItemType Directory -Path $swmDir -Force
                $swmName = if ($isMedia) { 'install.swm' } else { "$baseName.swm" }
                $swmPath = Join-Path $swmDir $swmName

                Get-ChildItem -LiteralPath $swmDir -Filter '*.swm' -File -ErrorAction SilentlyContinue |
                    Remove-Item -Force -ErrorAction SilentlyContinue

                Invoke-WimDism -Arguments ('/Split-Image /ImageFile:"{0}" /SWMFile:"{1}" /FileSize:{2}' -f $wimPath, $swmPath, $Job.SplitSizeMB) -Text 'Splitting image' -Sync $Sync

                $swmFiles = @(Get-ChildItem -LiteralPath $swmDir -Filter '*.swm' -File | Sort-Object Name)
                if ($swmFiles.Count -eq 0) { throw 'DISM reported success but produced no .swm files. Aborting - nothing was deleted.' }
                Write-WimLog "Created $($swmFiles.Count) .swm part(s):" -Level Ok
                foreach ($f in $swmFiles) { Write-WimLog ("  {0} - {1}" -f $f.Name, (Format-WimSize $f.Length)) -Level Raw }

                $oversize = $swmFiles | Where-Object { $_.Length -ge 4GB }
                if ($oversize) { throw "One or more .swm parts are >= 4 GiB and will not fit on FAT32: $($oversize.Name -join ', ')" }

                # Only now is it safe to drop the WIM - and only from the working copy, never the source.
                if ($wimPath -ne $source) {
                    Remove-Item -LiteralPath $wimPath -Force
                    Write-WimLog 'Removed install.wim from the working copy (the source is untouched).' -Level Info
                }
                Set-WimStep 4 Done
            }
            Assert-NotCancelled

            # === Step 5: rebuild ISO ===========================================
            if (-not $isMedia) {
                Set-WimStep 5 Skipped 'source was a bare image'
                Set-WimStep 6 Running
                if ($swmFiles.Count -eq 0) {
                    # Customized but small enough: deliver the customized WIM itself.
                    $null = New-Item -ItemType Directory -Path $bareOut -Force
                    Move-Item -LiteralPath $wimPath -Destination (Join-Path $bareOut "$baseName.wim") -Force
                }
                $result.Success = $true
                $result.OutputPath = $bareOut
                $result.MediaRoot = $bareOut
                if ($workDir -and $Job.CleanWorkFolder) { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue; $workDir = $null }
                $what = if ($swmFiles.Count) { "$($swmFiles.Count) .swm part(s)" } else { 'the customized image' }
                $result.Message = "Done. $what written to:`n$bareOut"
                Set-WimStep 6 Done
                Set-WimProgress -Percent 100 -Text 'Complete'
                return $result
            }

            Set-WimStep 5 Running
            Set-WimProgress -Percent 0 -Text 'Building bootable ISO'

            $newIso = Join-Path $outputRoot "$baseName`_FAT32.iso"
            if (Test-Path -LiteralPath $newIso) {
                $newIso = Join-Path $outputRoot "$baseName`_FAT32_$stamp.iso"
            }

            $biosBoot = Join-Path $mediaDir 'boot\etfsboot.com'
            $uefiBoot = Join-Path $mediaDir 'efi\microsoft\boot\efisys.bin'
            $hasBios  = Test-Path -LiteralPath $biosBoot
            $hasUefi  = Test-Path -LiteralPath $uefiBoot

            if (-not $hasUefi) {
                throw "efi\microsoft\boot\efisys.bin is missing from the media - the rebuilt ISO could not boot UEFI."
            }

            # Without -bootdata the ISO is not bootable.
            $bootData = if ($hasBios) {
                '-bootdata:2#p0,e,b"{0}"#pEF,e,b"{1}"' -f $biosBoot, $uefiBoot
            }
            else {
                Write-WimLog 'boot\etfsboot.com not present (UEFI-only / ARM64 media) - building a UEFI-only bootable ISO.' -Level Warn
                '-bootdata:1#pEF,e,b"{0}"' -f $uefiBoot
            }

            # oscdimg takes the label as -l<value> with no quoting support, so strip anything awkward.
            $label = if ($isoLabel) { ($isoLabel -replace '[^\w\-]', '_').Trim('_') } else { '' }
            if ($label.Length -gt 32) { $label = $label.Substring(0, 32) }
            $labelArg = if ($label) { " -l$label" } else { '' }

            $oscArgs = '-m -o -u2 -udfver102{0} {1} "{2}" "{3}"' -f $labelArg, $bootData, $mediaDir, $newIso
            $code = Invoke-WimProcess -FilePath $script:OscdimgPath -Arguments $oscArgs -Sync $Sync -OnLine {
                param($line)
                if ($line -match '(\d+)%') { Set-WimProgress -Percent ([double]$Matches[1]) -Text 'Building bootable ISO' }
                else { Write-WimLog $line -Level Raw }
            }
            Assert-NotCancelled
            if ($code -ne 0) { throw "oscdimg failed with exit code $code." }
            if (-not (Test-Path -LiteralPath $newIso)) { throw 'oscdimg reported success but no ISO was produced.' }

            Set-WimStep 5 Done
            Assert-NotCancelled

            # === Step 6: verify + clean up =====================================
            Set-WimStep 6 Running
            Set-WimProgress -Percent -1 -Text 'Verifying output'

            $isoInfo = Get-Item -LiteralPath $newIso
            Write-WimLog "New ISO: $newIso ($(Format-WimSize $isoInfo.Length))" -Level Ok
            if (-not $changed -and $isoInfo.Length -lt ($sourceBytes * 0.5)) {
                Write-WimLog 'New ISO is much smaller than the source - verify its contents before use.' -Level Warn
            }

            if ($Job.ComputeHash) {
                Set-WimProgress -Percent -1 -Text 'Computing SHA256'
                $hash = (Get-FileHash -LiteralPath $newIso -Algorithm SHA256).Hash
                Write-WimLog "SHA256: $hash" -Level Info
            }

            # Keeping the extracted tree lets a follow-on USB write copy files directly instead
            # of re-mounting the ISO we just built.
            if ($Job.CleanWorkFolder -and -not $Job.KeepMediaForUsb) {
                Write-WimLog "Removing working folder $workDir" -Level Info
                Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
                $result.MediaRoot = $newIso
                $workDir = $null
            }
            else {
                Write-WimLog "Working folder kept at $workDir" -Level Info
                $result.MediaRoot = $mediaDir
            }

            Set-WimStep 6 Done
            Set-WimProgress -Percent 100 -Text 'Complete'

            $result.Success = $true
            $result.OutputPath = $newIso
            $parts = if ($swmFiles.Count) { "`n`n$($swmFiles.Count) .swm part(s), largest $(Format-WimSize ($swmFiles | Measure-Object Length -Maximum).Maximum)." } else { "`n`ninstall.wim fits on FAT32 without splitting." }
            $result.Message = "Done. Bootable FAT32-ready ISO created:`n$newIso$parts"
            return $result
        }
        catch [System.OperationCanceledException] {
            Write-WimLog 'Run cancelled by user.' -Level Warn
            $result.Message = 'Cancelled.'
            return $result
        }
        catch {
            Write-WimLog "FAILED: $($_.Exception.Message)" -Level Error
            if ($_.ScriptStackTrace) { Write-WimLog $_.ScriptStackTrace -Level Raw }
            $result.Message = $_.Exception.Message
            return $result
        }
        finally {
            # Always release the ISO, even on a hard failure.
            if ($mountedIso) {
                try {
                    Dismount-DiskImage -ImagePath $mountedIso -ErrorAction Stop | Out-Null
                    Write-WimLog 'Source ISO dismounted during cleanup.' -Level Info
                }
                catch { Write-WimLog "Could not dismount $mountedIso : $($_.Exception.Message)" -Level Warn }
            }
        }
    }

    function Get-WimJobSummary {
        <# Short human-readable list of what a job will customize. #>
        param([Parameter(Mandatory)][hashtable]$Job)
        $Job = Complete-WimJob $Job.Clone()
        $s = [System.Collections.Generic.List[string]]::new()
        if (@($Job.Editions | Where-Object { $_ }).Count) { $s.Add("editions: $(@($Job.Editions) -join ', ')") }
        $d = @($Job.DriverPaths | Where-Object { $_ }).Count + @($Job.DriverPacks | Where-Object { $_ }).Count
        if ($d) {
            $names = @(@($Job.DriverPacks | Where-Object { $_ } | ForEach-Object { $_.Model }) + @($Job.DriverPaths | Where-Object { $_ } | ForEach-Object { Split-Path $_ -Leaf }))
            $more = if ($names.Count -gt 3) { " and $($names.Count - 3) more" } else { '' }
            $s.Add("drivers: $(($names | Select-Object -First 3) -join ', ')$more")
        }
        if (@($Job.Languages | Where-Object { $_ }).Count) { $s.Add("languages: $(@($Job.Languages) -join ', ')$(if ($Job.DefaultLanguage) { " (default $($Job.DefaultLanguage))" })") }
        if (@($Job.Features | Where-Object { $_ }).Count) { $s.Add("features: $(@($Job.Features) -join ', ')") }
        $u = @()
        if ($Job.DownloadUpdates) { $u += 'latest cumulative update' }
        if ($Job.DynamicUpdates) { $u += 'Safe OS + Setup dynamic updates' }
        if (@($Job.UpdatePaths | Where-Object { $_ }).Count) { $u += 'own update files' }
        if ($u) { $s.Add("updates: $($u -join ', ')") }
        $a = @()
        if ($Job.AutopilotJson) { $a += 'profile JSON' }
        if ($Job.AutopilotHashScript) { $a += 'hardware hash script' }
        if ($a) { $s.Add("Autopilot: $($a -join ' + ')") }
        return @($s)
    }
}

. $Engine

#endregion

#region ---------------------------------------------------------------- Settings

function Get-WimSettings {
    $defaults = [ordered]@{
        WorkRoot        = Join-Path $env:SystemDrive 'WinMediaBuilder\Work'
        OutputRoot      = Join-Path $env:SystemDrive 'WinMediaBuilder\Output'
        LogDirectory    = Join-Path $env:SystemDrive 'WinMediaBuilder\Logs'
        SplitSizeMB     = 4000
        CleanWorkFolder = $true
        ComputeHash     = $false
        LastSource      = ''
        CreateNtfsRemainder = $true
        Customize       = $null
        Download        = $null
    }
    if (Test-Path -LiteralPath $script:SettingsPath) {
        try {
            $saved = Get-Content -LiteralPath $script:SettingsPath -Raw | ConvertFrom-Json
            foreach ($k in @($defaults.Keys)) {
                if ($saved.PSObject.Properties.Name -contains $k -and $null -ne $saved.$k) { $defaults[$k] = $saved.$k }
            }
        }
        catch { }
    }
    $defaults
}

function Save-WimSettings {
    param([Parameter(Mandatory)]$Settings)
    try {
        $dir = Split-Path -Parent $script:SettingsPath
        $null = New-Item -ItemType Directory -Path $dir -Force
        $Settings | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8
    }
    catch { }
}

#endregion

#region ---------------------------------------------------------------- Command line

if ($Cli) {
    $settings = Get-WimSettings
    $script:WimQueue = $null
    $script:WimCliSteps = $script:StepsSplit
    $cliSync = [hashtable]::Synchronized(@{ Cancel = $false; Running = $true })

    $work   = if ($WorkRoot) { $WorkRoot } else { $settings.WorkRoot }
    $out    = if ($OutputRoot) { $OutputRoot } else { $settings.OutputRoot }
    $logDir = if ($LogDirectory) { $LogDirectory } else { $settings.LogDirectory }
    $cache  = Join-Path $work 'Cache'

    try {
        # ---- look-ups -----------------------------------------------------------
        if ($ListUsb) {
            Get-WimUsbDisk | Format-Table Number, FriendlyName, @{ n = 'Size'; e = { Format-WimSize $_.SizeBytes } }, Letters -AutoSize
            exit 0
        }
        if ($ListDownloads) {
            Get-WimWindowsCatalog -Product $Product -CacheDir $cache |
                Where-Object { -not $PSBoundParameters.ContainsKey('Language') -or $_.LanguageCode -eq $Language } |
                Sort-Object LanguageCode, Architecture, Type |
                Format-Table Product, Build, LanguageCode, Architecture, Type, @{ n = 'Size'; e = { Format-WimSize $_.Size } }, @{ n = 'Editions'; e = { $_.Editions -join ', ' } } -AutoSize -Wrap
            exit 0
        }
        if ($ListEditions) {
            if (-not $SourcePath) { Write-Host 'Use -SourcePath with -ListEditions.' -ForegroundColor Red; exit 2 }
            Get-WimSourceImages -SourcePath $SourcePath |
                Format-Table Index, Name, EditionId, Version, Architecture, @{ n = 'Size'; e = { Format-WimSize $_.Size } } -AutoSize
            exit 0
        }
        if ($FindDriver) {
            $vendor = 'All'; $q = $FindDriver
            if ($FindDriver -match '^(Dell|HP|Lenovo):(.+)$') { $vendor = $Matches[1]; $q = $Matches[2] }
            $win = if ($Product -eq 'Windows 10') { 10 } else { 11 }
            Find-WimDriverPack -Query $q -Vendor $vendor -WindowsVersion $win -CacheDir $cache |
                Format-Table Vendor, Model, Os, Date, @{ n = 'Size'; e = { if ($_.Size) { Format-WimSize $_.Size } } } -AutoSize
            exit 0
        }

        # ---- build the job ------------------------------------------------------
        if (-not $Download -and -not $SourcePath) {
            Write-Host 'Give -SourcePath <iso|wim|esd> or -Download. See: Get-Help .\WinMediaBuilder.ps1 -Detailed' -ForegroundColor Red
            exit 2
        }
        $job = @{
            SourcePath      = $SourcePath
            WorkRoot        = $work
            OutputRoot      = $out
            CacheRoot       = $cache
            SplitSizeMB     = $SplitSizeMB
            CleanWorkFolder = -not $KeepWorkFolder
            ComputeHash     = [bool]$Sha256
            KeepMediaForUsb = $UsbDisk -ge 0
            Editions        = @($Editions)
            DriverPaths     = @($DriverPath)
            DriverPacks     = @()
            UpdatePaths     = @($UpdatePath)
            DownloadUpdates = [bool]$Updates
            DynamicUpdates  = [bool]$DynamicUpdates
            LanguageSources = @($LanguageSource)
            Languages       = @($AddLanguage)
            DefaultLanguage = $DefaultLanguage
            Features        = @($Feature)
            AutopilotJson   = $AutopilotJson
            AutopilotHashScript = [bool]$AutopilotHashScript
        }
        if ($Download) {
            $job.Download = Find-WimWindowsDownload -Product $Product -Language $Language.ToLowerInvariant() -Architecture $Architecture -Type $EditionGroup -CacheDir $cache
            Write-Host "Download: $($job.Download.FileName) ($(Format-WimSize $job.Download.Size))"
        }
        if ($DriverModel) {
            $target = if ($job.Download) { Get-WimDriverTarget -Build $job.Download.Build }
                      else { Get-WimDriverTarget -Build (@(Get-WimSourceImages -SourcePath $SourcePath)[0].Version) }
            foreach ($dm in $DriverModel) {
                $vendor = 'All'; $q = $dm
                if ($dm -match '^(Dell|HP|Lenovo):(.+)$') { $vendor = $Matches[1]; $q = $Matches[2] }
                $hits = @(Find-WimDriverPack -Query $q -Vendor $vendor -WindowsVersion $target.Windows -Release $target.Release -CacheDir $cache)
                $exact = @($hits | Where-Object { $_.Model -like "*$q" })
                if ($hits.Count -gt 1 -and $exact.Count -eq 1) { $hits = $exact }
                if ($hits.Count -ne 1) {
                    Write-Host "'$dm' matches $($hits.Count) models - be more specific:" -ForegroundColor Red
                    $hits | Select-Object -First 15 | ForEach-Object { Write-Host "  $($_.Vendor): $($_.Model)" }
                    exit 2
                }
                Write-Host "Drivers: $($hits[0].Vendor) $($hits[0].Model) - $($hits[0].Os), $($hits[0].Date)"
                $job.DriverPacks += $hits[0]
            }
        }

        # Confirm a USB wipe before hours of work, not after.
        $usbJob = $null
        if ($UsbDisk -ge 0) {
            if (-not (Test-WimElevated)) { Write-Host 'Writing to USB needs an elevated PowerShell.' -ForegroundColor Red; exit 2 }
            $disk = Get-WimUsbDisk | Where-Object { $_.Number -eq $UsbDisk } | Select-Object -First 1
            if (-not $disk) { Write-Host "Disk $UsbDisk is not a removable USB disk. Use -ListUsb." -ForegroundColor Red; exit 2 }
            if (-not $Yes) {
                Write-Host "Disk $($disk.Display) will be ERASED completely." -ForegroundColor Yellow
                if ((Read-Host 'Type ERASE to continue') -cne 'ERASE') { Write-Host 'Stopped. Nothing was changed.'; exit 2 }
            }
            $usbJob = @{
                DiskNumber = $disk.Number; ExpectName = $disk.FriendlyName; ExpectSerial = $disk.SerialNumber
                ExpectSize = [long]$disk.SizeBytes; MediaPath = ''; CreateNtfsRemainder = -not $NoNtfs
                BootLabel = 'WINSETUP'; DataLabel = 'DATA'
            }
        }

        $null = New-Item -ItemType Directory -Path $logDir -Force
        $script:WimLogPath = Join-Path $logDir ("{0}_{1}.log" -f $script:AppSlug, (Get-Date -Format 'yyyyMMdd-HHmmss'))
        Set-Content -LiteralPath $script:WimLogPath -Value "# $($script:AppName) $($script:AppVersion) log (command line) - $(Get-Date -Format s)" -Encoding UTF8
        Write-Host "Log file: $($script:WimLogPath)"

        $r = @(Invoke-WimSplitJob -Job $job -Sync $cliSync)[-1]
        Write-Host ''
        if (-not $r.Success) { Write-Host "FAILED: $($r.Message)" -ForegroundColor Red; exit 1 }
        Write-Host $r.Message -ForegroundColor Green

        if ($usbJob) {
            if (-not $r.MediaRoot) { Write-Host 'Nothing to write to USB.' -ForegroundColor Yellow; exit 0 }
            $usbJob.MediaPath = $r.MediaRoot
            $script:WimCliSteps = $script:StepsUsb
            $u = @(Invoke-WimUsbPrep -Job $usbJob -Sync $cliSync)[-1]
            if (-not $u.Success) { Write-Host "USB FAILED: $($u.Message)" -ForegroundColor Red; exit 1 }
            Write-Host $u.Message -ForegroundColor Green
            if ($job.CleanWorkFolder -and $r.MediaRoot -and (Test-Path -LiteralPath (Join-Path $r.MediaRoot 'sources'))) {
                Remove-Item -LiteralPath (Split-Path -Parent $r.MediaRoot) -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        exit 0
    }
    catch {
        Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
        exit 1
    }
}

#endregion

#region ---------------------------------------------------------------- UI

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Windows.Forms

if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    Write-Warning "PowerShell is running MTA. Relaunch with: powershell.exe -STA -File `"$PSCommandPath`""
}

$Xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="WinMedia Builder" Height="900" Width="1280" MinHeight="720" MinWidth="1000"
        ResizeMode="CanResize" SizeToContent="Manual" AllowDrop="True"
        WindowStartupLocation="CenterScreen" Background="#FF202020" Foreground="#FFFFFFFF"
        FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13"
        TextOptions.TextFormattingMode="Display" UseLayoutRounding="True">

  <Window.Resources>
    <!-- Windows 11 dark palette -->
    <SolidColorBrush x:Key="Bg0"     Color="#202020"/>
    <SolidColorBrush x:Key="Bg1"     Color="#2B2B2B"/>
    <SolidColorBrush x:Key="Bg2"     Color="#1F1F1F"/>
    <SolidColorBrush x:Key="Bg3"     Color="#3A3A3A"/>
    <SolidColorBrush x:Key="Line"    Color="#3B3B3B"/>
    <SolidColorBrush x:Key="Fg0"     Color="#FFFFFF"/>
    <SolidColorBrush x:Key="Fg1"     Color="#D0D0D0"/>
    <SolidColorBrush x:Key="Muted"   Color="#9D9D9D"/>
    <SolidColorBrush x:Key="Accent"  Color="#4CC2FF"/>
    <SolidColorBrush x:Key="OnAccent" Color="#002B40"/>
    <SolidColorBrush x:Key="Ok"      Color="#6CCB5F"/>
    <SolidColorBrush x:Key="Warn"    Color="#FCE100"/>
    <SolidColorBrush x:Key="Err"     Color="#FF99A4"/>
    <SolidColorBrush x:Key="Danger"  Color="#C42B1C"/>
    <SolidColorBrush x:Key="WarnBg"  Color="#33FCE100"/>
    <SolidColorBrush x:Key="DangerBg" Color="#22C42B1C"/>
    <FontFamily x:Key="Icons">Segoe Fluent Icons, Segoe MDL2 Assets</FontFamily>
    <BooleanToVisibilityConverter x:Key="B2V"/>

    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{StaticResource Bg1}"/>
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="20,16"/>
      <Setter Property="Margin" Value="0,0,0,12"/>
      <Setter Property="BorderBrush" Value="{StaticResource Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
    </Style>

    <!-- Numbered circle in front of each card title -->
    <Style x:Key="StepNum" TargetType="Border">
      <Setter Property="Width" Value="24"/>
      <Setter Property="Height" Value="24"/>
      <Setter Property="CornerRadius" Value="12"/>
      <Setter Property="Background" Value="{StaticResource Accent}"/>
      <Setter Property="Margin" Value="0,0,10,0"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
    <Style x:Key="StepNumText" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{StaticResource OnAccent}"/>
      <Setter Property="FontWeight" Value="Bold"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="HorizontalAlignment" Value="Center"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
    <Style x:Key="CardTitle" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
    <Style x:Key="CardHint" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{StaticResource Muted}"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>

    <Style x:Key="FieldLabel" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{StaticResource Fg1}"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Margin" Value="0,0,12,0"/>
    </Style>

    <!-- Text field with a placeholder: put the placeholder text in Tag. -->
    <Style x:Key="Field" TargetType="TextBox">
      <Setter Property="Background" Value="{StaticResource Bg2}"/>
      <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
      <Setter Property="CaretBrush" Value="{StaticResource Accent}"/>
      <Setter Property="SelectionBrush" Value="{StaticResource Accent}"/>
      <Setter Property="BorderBrush" Value="{StaticResource Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="10,0"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="bd" Background="{TemplateBinding Background}" CornerRadius="5"
                    BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}"
                    Padding="{TemplateBinding Padding}">
              <Grid>
                <TextBlock x:Name="ph" Text="{TemplateBinding Tag}" Foreground="{StaticResource Muted}"
                           Margin="2,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False"
                           TextTrimming="CharacterEllipsis" Visibility="Collapsed"/>
                <ScrollViewer x:Name="PART_ContentHost" VerticalAlignment="Center"/>
              </Grid>
            </Border>
            <ControlTemplate.Triggers>
              <MultiTrigger>
                <MultiTrigger.Conditions>
                  <Condition Property="Text" Value=""/>
                  <Condition Property="IsKeyboardFocused" Value="False"/>
                </MultiTrigger.Conditions>
                <Setter TargetName="ph" Property="Visibility" Value="Visible"/>
              </MultiTrigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="BorderBrush" Value="#FF555555"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="bd" Property="BorderBrush" Value="{StaticResource Accent}"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Opacity" Value="0.5"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Background" Value="{StaticResource Bg3}"/>
      <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
      <Setter Property="BorderBrush" Value="#FF484848"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="MinHeight" Value="34"/>
      <Setter Property="Padding" Value="16,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="SnapsToDevicePixels" Value="True"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}" CornerRadius="5"
                    BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.85"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.7"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.35"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="BtnIcon" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Width" Value="38"/>
      <Setter Property="Padding" Value="0"/>
      <Setter Property="FontFamily" Value="{StaticResource Icons}"/>
      <Setter Property="FontSize" Value="15"/>
    </Style>

    <Style x:Key="BtnPrimary" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Background" Value="{StaticResource Accent}"/>
      <Setter Property="BorderBrush" Value="{StaticResource Accent}"/>
      <Setter Property="Foreground" Value="{StaticResource OnAccent}"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="MinHeight" Value="38"/>
      <Setter Property="Padding" Value="28,0"/>
    </Style>

    <Style x:Key="BtnDanger" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Background" Value="{StaticResource Danger}"/>
      <Setter Property="BorderBrush" Value="{StaticResource Danger}"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
    </Style>

    <!-- Small text link, used for "Advanced folders" -->
    <Style x:Key="LinkToggle" TargetType="ToggleButton">
      <Setter Property="Foreground" Value="{StaticResource Accent}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ToggleButton">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <TextBlock x:Name="chev" Text="&#xE76C;" FontFamily="{StaticResource Icons}" FontSize="10"
                         VerticalAlignment="Center" Margin="0,1,8,0" Foreground="{TemplateBinding Foreground}"/>
              <ContentPresenter VerticalAlignment="Center"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="chev" Property="Text" Value="&#xE70D;"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True"><Setter Property="Opacity" Value="0.8"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="Chk" TargetType="CheckBox">
      <Setter Property="Foreground" Value="{StaticResource Fg1}"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Margin" Value="0,0,24,0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Border x:Name="box" Width="18" Height="18" CornerRadius="4"
                      Background="{StaticResource Bg2}" BorderBrush="#FF6E6E6E" BorderThickness="1"
                      VerticalAlignment="Center">
                <Path x:Name="tick" Data="M 2,6 L 6,10 L 12,2" Stroke="{StaticResource OnAccent}" StrokeThickness="2"
                      Visibility="Collapsed" StrokeEndLineCap="Round" StrokeStartLineCap="Round"
                      HorizontalAlignment="Center" VerticalAlignment="Center"/>
              </Border>
              <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="box" Property="Background" Value="{StaticResource Accent}"/>
                <Setter TargetName="box" Property="BorderBrush" Value="{StaticResource Accent}"/>
                <Setter TargetName="tick" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="DarkCombo" TargetType="ComboBox">
      <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="Height" Value="34"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="ItemContainerStyle">
        <Setter.Value>
          <Style TargetType="ComboBoxItem">
            <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Padding" Value="12,8"/>
            <Setter Property="Template">
              <Setter.Value>
                <ControlTemplate TargetType="ComboBoxItem">
                  <Border x:Name="ib" Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"
                          CornerRadius="4" Margin="4,2">
                    <ContentPresenter/>
                  </Border>
                  <ControlTemplate.Triggers>
                    <Trigger Property="IsHighlighted" Value="True">
                      <Setter TargetName="ib" Property="Background" Value="{StaticResource Bg3}"/>
                    </Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
              </Setter.Value>
            </Setter>
          </Style>
        </Setter.Value>
      </Setter>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBox">
            <Grid TextElement.Foreground="{StaticResource Fg0}">
              <ToggleButton Focusable="False" ClickMode="Press"
                            IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="ToggleButton">
                    <Border Background="{StaticResource Bg2}" CornerRadius="5"
                            BorderBrush="{StaticResource Line}" BorderThickness="1">
                      <Grid>
                        <Grid.ColumnDefinitions>
                          <ColumnDefinition Width="*"/>
                          <ColumnDefinition Width="32"/>
                        </Grid.ColumnDefinitions>
                        <TextBlock Grid.Column="1" Text="&#xE70D;" FontFamily="{StaticResource Icons}" FontSize="11"
                                   Foreground="{StaticResource Fg1}"
                                   HorizontalAlignment="Center" VerticalAlignment="Center"/>
                      </Grid>
                    </Border>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter Margin="12,0,36,0" VerticalAlignment="Center" IsHitTestVisible="False"
                                Content="{TemplateBinding SelectionBoxItem}"
                                ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
              <Popup x:Name="PART_Popup" Placement="Bottom" AllowsTransparency="True" Focusable="False"
                     IsOpen="{TemplateBinding IsDropDownOpen}" PopupAnimation="Fade">
                <Border Background="#FF2C2C2C" BorderBrush="{StaticResource Line}" BorderThickness="1"
                        CornerRadius="6" Margin="0,4,0,0" Padding="0,4" MaxHeight="280"
                        MinWidth="{TemplateBinding ActualWidth}">
                  <ScrollViewer><ItemsPresenter/></ScrollViewer>
                </Border>
              </Popup>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Implicit (no x:Key) so it also themes the log console and the combo dropdown. -->
    <Style TargetType="ScrollBar">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Width" Value="10"/>
      <Setter Property="MinWidth" Value="10"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent" SnapsToDevicePixels="True">
              <Track x:Name="PART_Track" Orientation="{TemplateBinding Orientation}" IsDirectionReversed="True">
                <Track.DecreaseRepeatButton>
                  <RepeatButton Command="ScrollBar.PageUpCommand" Opacity="0" Focusable="False" IsTabStop="False"/>
                </Track.DecreaseRepeatButton>
                <Track.Thumb>
                  <Thumb x:Name="th">
                    <Thumb.Template>
                      <ControlTemplate TargetType="Thumb">
                        <Border x:Name="tb" Background="#FF5A5A5A" CornerRadius="4" Margin="2"/>
                        <ControlTemplate.Triggers>
                          <Trigger Property="IsMouseOver" Value="True">
                            <Setter TargetName="tb" Property="Background" Value="{StaticResource Muted}"/>
                          </Trigger>
                          <Trigger Property="IsDragging" Value="True">
                            <Setter TargetName="tb" Property="Background" Value="{StaticResource Accent}"/>
                          </Trigger>
                        </ControlTemplate.Triggers>
                      </ControlTemplate>
                    </Thumb.Template>
                  </Thumb>
                </Track.Thumb>
                <Track.IncreaseRepeatButton>
                  <RepeatButton Command="ScrollBar.PageDownCommand" Opacity="0" Focusable="False" IsTabStop="False"/>
                </Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="Orientation" Value="Horizontal">
                <Setter TargetName="PART_Track" Property="IsDirectionReversed" Value="False"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Width" Value="Auto"/>
          <Setter Property="MinWidth" Value="0"/>
          <Setter Property="Height" Value="10"/>
          <Setter Property="MinHeight" Value="10"/>
        </Trigger>
      </Style.Triggers>
    </Style>

    <Style x:Key="DarkList" TargetType="ListBox">
      <Setter Property="Background" Value="{StaticResource Bg2}"/>
      <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
      <Setter Property="BorderBrush" Value="{StaticResource Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="2"/>
      <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
      <Setter Property="ItemContainerStyle">
        <Setter.Value>
          <Style TargetType="ListBoxItem">
            <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
            <Setter Property="Padding" Value="10,6"/>
            <Setter Property="Template">
              <Setter.Value>
                <ControlTemplate TargetType="ListBoxItem">
                  <Border x:Name="li" Background="Transparent" Padding="{TemplateBinding Padding}" CornerRadius="4" Margin="2,1">
                    <ContentPresenter/>
                  </Border>
                  <ControlTemplate.Triggers>
                    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="li" Property="Background" Value="#FF2D2D2D"/></Trigger>
                    <Trigger Property="IsSelected" Value="True"><Setter TargetName="li" Property="Background" Value="#FF3A3A3A"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
              </Setter.Value>
            </Setter>
          </Style>
        </Setter.Value>
      </Setter>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBox">
            <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="5" Padding="{TemplateBinding Padding}">
              <ScrollViewer Focusable="False"><ItemsPresenter/></ScrollViewer>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="SectionTitle" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{StaticResource Fg0}"/>
      <Setter Property="FontSize" Value="14"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="0,0,0,4"/>
    </Style>

    <Style x:Key="Bar" TargetType="ProgressBar">
      <Setter Property="Height" Value="4"/>
      <Setter Property="Foreground" Value="{StaticResource Accent}"/>
      <Setter Property="Background" Value="{StaticResource Bg3}"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ProgressBar">
            <Grid x:Name="root" ClipToBounds="True">
              <Border CornerRadius="2" Background="{TemplateBinding Background}"/>
              <Border x:Name="PART_Track"/>
              <Border x:Name="PART_Indicator" CornerRadius="2" Background="{TemplateBinding Foreground}"
                      HorizontalAlignment="Left"/>
              <Border x:Name="pulse" CornerRadius="2" Background="{TemplateBinding Foreground}"
                      Opacity="0" Visibility="Collapsed"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsIndeterminate" Value="True">
                <Setter TargetName="PART_Indicator" Property="Visibility" Value="Collapsed"/>
                <Setter TargetName="pulse" Property="Visibility" Value="Visible"/>
                <Trigger.EnterActions>
                  <BeginStoryboard x:Name="pulseSb">
                    <Storyboard RepeatBehavior="Forever">
                      <DoubleAnimation Storyboard.TargetName="pulse" Storyboard.TargetProperty="Opacity"
                                       From="0.15" To="0.9" Duration="0:0:0.9" AutoReverse="True"/>
                    </Storyboard>
                  </BeginStoryboard>
                </Trigger.EnterActions>
                <Trigger.ExitActions>
                  <StopStoryboard BeginStoryboardName="pulseSb"/>
                </Trigger.ExitActions>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Grid Grid.Row="0" Margin="24,20,24,8">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*" MinHeight="140"/>
      </Grid.RowDefinitions>

      <!-- Header -->
      <Grid Grid.Row="0" Margin="0,0,0,16">
        <StackPanel Orientation="Horizontal">
          <Border Width="44" Height="44" CornerRadius="10" Background="{StaticResource Accent}" Margin="0,0,14,0">
            <TextBlock Text="&#xE88E;" FontFamily="{StaticResource Icons}" FontSize="22"
                       Foreground="{StaticResource OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Text="WinMedia Builder" Foreground="{StaticResource Fg0}" FontSize="22" FontWeight="SemiBold"
                       FontFamily="Segoe UI Variable Display, Segoe UI"/>
            <TextBlock x:Name="TxtSubtitle" Foreground="{StaticResource Muted}" FontSize="12.5" Margin="0,2,0,0"
                       Text="Split install.wim for FAT32, rebuild a bootable ISO, and write a bootable USB stick"/>
          </StackPanel>
        </StackPanel>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
          <Border x:Name="BadgeAdmin" CornerRadius="12" Padding="12,5" Background="{StaticResource Bg1}"
                  BorderBrush="{StaticResource Line}" BorderThickness="1" Margin="0,0,8,0">
            <StackPanel Orientation="Horizontal">
              <TextBlock Text="&#xEA18;" FontFamily="{StaticResource Icons}" FontSize="12" Margin="0,1,7,0"
                         Foreground="{Binding Foreground, ElementName=TxtAdmin}" VerticalAlignment="Center"/>
              <TextBlock x:Name="TxtAdmin" FontSize="12" Foreground="{StaticResource Fg1}" Text="admin" VerticalAlignment="Center"/>
            </StackPanel>
          </Border>
          <Border x:Name="BadgeAdk" CornerRadius="12" Padding="12,5" Background="{StaticResource Bg1}"
                  BorderBrush="{StaticResource Line}" BorderThickness="1">
            <StackPanel Orientation="Horizontal">
              <TextBlock Text="&#xE90F;" FontFamily="{StaticResource Icons}" FontSize="12" Margin="0,1,7,0"
                         Foreground="{Binding Foreground, ElementName=TxtAdk}" VerticalAlignment="Center"/>
              <TextBlock x:Name="TxtAdk" FontSize="12" Foreground="{StaticResource Fg1}" Text="ADK" VerticalAlignment="Center"/>
            </StackPanel>
          </Border>
        </StackPanel>
      </Grid>

      <!-- ADK missing banner (shown only when oscdimg.exe is not found) -->
      <Border x:Name="AdkBanner" Grid.Row="1" CornerRadius="8" Padding="16,12" Margin="0,0,0,12"
              Background="{StaticResource WarnBg}" BorderBrush="#66FCE100" BorderThickness="1" Visibility="Collapsed">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <TextBlock Grid.Column="0" Text="&#xE7BA;" FontFamily="{StaticResource Icons}" FontSize="18"
                     Foreground="{StaticResource Warn}" VerticalAlignment="Center" Margin="0,0,14,0"/>
          <StackPanel Grid.Column="1" VerticalAlignment="Center">
            <TextBlock Text="Windows ADK Deployment Tools are not installed" Foreground="{StaticResource Fg0}"
                       FontWeight="SemiBold" FontSize="13.5"/>
            <TextBlock Foreground="{StaticResource Fg1}" FontSize="12.5" TextWrapping="Wrap" Margin="0,2,0,0"
                       Text="They are needed to rebuild a bootable ISO (oscdimg.exe). Only this one feature is installed, not the full ADK or the WinPE add-on."/>
          </StackPanel>
          <Button x:Name="BtnAdk" Grid.Column="2" Style="{StaticResource BtnPrimary}" Margin="16,0,0,0">
            <StackPanel Orientation="Horizontal">
              <TextBlock Text="&#xE896;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
              <TextBlock Text="Install Deployment Tools" VerticalAlignment="Center"/>
            </StackPanel>
          </Button>
        </Grid>
      </Border>

      <!-- Steps 1-3 -->
      <Grid Grid.Row="2">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="12"/>
          <ColumnDefinition Width="430"/>
        </Grid.ColumnDefinitions>

        <StackPanel Grid.Column="0">
          <!-- 1. Source -->
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
                <Border Style="{StaticResource StepNum}"><TextBlock Text="1" Style="{StaticResource StepNumText}"/></Border>
                <TextBlock Text="Choose Windows media" Style="{StaticResource CardTitle}"/>
              </StackPanel>
              <Grid>
                <Grid.ColumnDefinitions>
                  <ColumnDefinition Width="*"/>
                  <ColumnDefinition Width="Auto"/>
                  <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBox x:Name="TxtSource" Grid.Column="0" Style="{StaticResource Field}" Height="40"
                         Tag="Drop a Windows ISO, install.wim or install.esd here, click Browse, or Download from Microsoft"/>
                <Button x:Name="BtnBrowseSource" Grid.Column="1" Style="{StaticResource Btn}" Margin="8,0,0,0" MinHeight="40">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="&#xED25;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
                    <TextBlock Text="Browse" VerticalAlignment="Center"/>
                  </StackPanel>
                </Button>
                <Button x:Name="BtnDownload" Grid.Column="2" Style="{StaticResource Btn}" Margin="8,0,0,0" MinHeight="40"
                        ToolTip="Download Windows directly from Microsoft">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="&#xE896;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
                    <TextBlock Text="Download" VerticalAlignment="Center"/>
                  </StackPanel>
                </Button>
              </Grid>
              <TextBlock x:Name="TxtSourceInfo" Style="{StaticResource CardHint}" Margin="2,8,0,0"
                         Text="The source file is opened read-only and is never modified."/>
            </StackPanel>
          </Border>

          <!-- 2. Customize -->
          <Border Style="{StaticResource Card}">
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
              </Grid.ColumnDefinitions>
              <StackPanel Grid.Column="0">
                <StackPanel Orientation="Horizontal" Margin="0,0,0,8">
                  <Border Style="{StaticResource StepNum}"><TextBlock Text="2" Style="{StaticResource StepNumText}"/></Border>
                  <TextBlock Text="Customize Windows" Style="{StaticResource CardTitle}"/>
                  <TextBlock Text="optional" Foreground="{StaticResource Muted}" FontSize="12.5" VerticalAlignment="Center" Margin="8,1,0,0"/>
                </StackPanel>
                <TextBlock x:Name="TxtCustomSummary" Style="{StaticResource CardHint}" Margin="34,0,12,0" FontSize="12.5"
                           Text="Nothing chosen."/>
              </StackPanel>
              <Button x:Name="BtnCustomize" Grid.Column="1" Style="{StaticResource Btn}" VerticalAlignment="Center">
                <StackPanel Orientation="Horizontal">
                  <TextBlock Text="&#xE713;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
                  <TextBlock Text="Customize" VerticalAlignment="Center"/>
                </StackPanel>
              </Button>
            </Grid>
          </Border>

          <!-- 3. Output -->
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
                <Border Style="{StaticResource StepNum}"><TextBlock Text="3" Style="{StaticResource StepNumText}"/></Border>
                <TextBlock Text="Where to save the new ISO" Style="{StaticResource CardTitle}"/>
              </StackPanel>
              <Grid Margin="0,0,0,12">
                <Grid.ColumnDefinitions>
                  <ColumnDefinition Width="110"/>
                  <ColumnDefinition Width="*"/>
                  <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock Grid.Column="0" Text="Output folder" Style="{StaticResource FieldLabel}"/>
                <TextBox   x:Name="TxtOutput" Grid.Column="1" Style="{StaticResource Field}"/>
                <Button    x:Name="BtnBrowseOutput" Grid.Column="2" Content="&#xED25;" ToolTip="Choose folder"
                           Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
              </Grid>

              <WrapPanel>
                <StackPanel Orientation="Horizontal" Margin="0,0,24,8">
                  <TextBlock Text="Max part size" Style="{StaticResource FieldLabel}"/>
                  <TextBox x:Name="TxtSplitSize" Style="{StaticResource Field}" Width="72" Margin="0,0,8,0"
                           HorizontalContentAlignment="Right"/>
                  <TextBlock Text="MB" Style="{StaticResource FieldLabel}"/>
                </StackPanel>
                <CheckBox x:Name="ChkClean" Style="{StaticResource Chk}" Margin="0,0,24,8" Content="Delete work folder when done"/>
                <CheckBox x:Name="ChkHash"  Style="{StaticResource Chk}" Margin="0,0,24,8" Content="Calculate SHA256 of the new ISO"/>
              </WrapPanel>

              <ToggleButton x:Name="TglAdvanced" Style="{StaticResource LinkToggle}" Content="Work and log folders"
                            Margin="0,6,0,0" HorizontalAlignment="Left"/>
              <StackPanel Margin="0,12,0,0"
                          Visibility="{Binding IsChecked, ElementName=TglAdvanced, Converter={StaticResource B2V}}">
                <Grid Margin="0,0,0,8">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="110"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Work folder" Style="{StaticResource FieldLabel}"/>
                  <TextBox   x:Name="TxtWork" Grid.Column="1" Style="{StaticResource Field}"/>
                  <Button    x:Name="BtnBrowseWork" Grid.Column="2" Content="&#xED25;" ToolTip="Choose folder"
                             Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
                </Grid>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="110"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Log folder" Style="{StaticResource FieldLabel}"/>
                  <TextBox   x:Name="TxtLog" Grid.Column="1" Style="{StaticResource Field}"/>
                  <Button    x:Name="BtnBrowseLog" Grid.Column="2" Content="&#xED25;" ToolTip="Choose folder"
                             Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
                </Grid>
                <TextBlock Style="{StaticResource CardHint}" Margin="110,6,0,0"
                           Text="The work folder holds the extracted media during the run and needs about the size of the ISO free."/>
              </StackPanel>
            </StackPanel>
          </Border>
        </StackPanel>

        <!-- 3. USB (optional, destructive) -->
        <Border Grid.Column="2" Style="{StaticResource Card}" VerticalAlignment="Stretch" Margin="0,0,0,12">
          <StackPanel>
            <StackPanel Orientation="Horizontal" Margin="0,0,0,4">
              <Border Style="{StaticResource StepNum}"><TextBlock Text="4" Style="{StaticResource StepNumText}"/></Border>
              <TextBlock Text="USB stick" Style="{StaticResource CardTitle}"/>
              <TextBlock Text="optional" Foreground="{StaticResource Muted}" FontSize="12.5"
                         VerticalAlignment="Center" Margin="8,1,0,0"/>
            </StackPanel>
            <TextBlock Style="{StaticResource CardHint}" Margin="34,0,0,12"
                       Text="Makes a bootable FAT32 stick. The whole stick is erased."/>

            <Grid Margin="0,0,0,8">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
              </Grid.ColumnDefinitions>
              <ComboBox x:Name="CmbUsb" Grid.Column="0" Style="{StaticResource DarkCombo}"/>
              <Button x:Name="BtnRefreshUsb" Grid.Column="1" Content="&#xE72C;" ToolTip="Look for USB sticks again"
                      Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
            </Grid>

            <Grid Margin="0,0,0,4">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
              </Grid.ColumnDefinitions>
              <TextBox x:Name="TxtMedia" Grid.Column="0" Style="{StaticResource Field}"
                       Tag="Media to copy (blank = the new ISO)"/>
              <Button  x:Name="BtnBrowseMedia" Grid.Column="1" Content="&#xED25;" ToolTip="Choose a folder or an ISO"
                       Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
            </Grid>
            <TextBlock Style="{StaticResource CardHint}" Margin="2,0,0,12"
                       Text="A folder or an ISO. Leave it blank to use the media made by Start."/>

            <CheckBox x:Name="ChkNtfs" Style="{StaticResource Chk}" Margin="0,0,0,12" Content="Use the leftover space as an NTFS partition"/>

            <Border CornerRadius="6" Padding="12,10" Background="{StaticResource DangerBg}" Margin="0,0,0,14"
                    BorderBrush="#55C42B1C" BorderThickness="1">
              <Grid>
                <Grid.ColumnDefinitions>
                  <ColumnDefinition Width="Auto"/>
                  <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                <TextBlock Text="&#xE7BA;" FontFamily="{StaticResource Icons}" FontSize="14"
                           Foreground="{StaticResource Err}" Margin="0,1,10,0" VerticalAlignment="Top"/>
                <TextBlock x:Name="TxtUsbPlan" Grid.Column="1" Foreground="{StaticResource Warn}" FontSize="12.5"
                           TextWrapping="Wrap" Text="Select a disk to see the partition plan."/>
              </Grid>
            </Border>

            <CheckBox x:Name="ChkUsbAfterSplit" Style="{StaticResource Chk}" Margin="0,0,0,12"
                      Content="Write to the USB stick when the ISO is done"/>
            <Button x:Name="BtnPrepUsb" Style="{StaticResource BtnDanger}" HorizontalAlignment="Stretch">
              <StackPanel Orientation="Horizontal">
                <TextBlock Text="&#xE88E;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
                <TextBlock Text="Erase and write USB stick now" VerticalAlignment="Center"/>
              </StackPanel>
            </Button>
          </StackPanel>
        </Border>
      </Grid>

      <!-- Progress + log -->
      <Grid Grid.Row="3">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="280"/>
          <ColumnDefinition Width="12"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <Border Grid.Column="0" Style="{StaticResource Card}" Margin="0">
          <StackPanel>
            <TextBlock Text="Progress" Style="{StaticResource CardTitle}" Margin="0,0,0,12"/>
            <ItemsControl x:Name="StepList"/>
          </StackPanel>
        </Border>

        <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0" Padding="16,14">
          <Grid>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="*"/>
            </Grid.RowDefinitions>
            <Grid Grid.Row="0" Margin="0,0,0,10">
              <TextBlock Text="Log" Style="{StaticResource CardTitle}"/>
              <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="BtnOpenLog" Style="{StaticResource Btn}" MinHeight="28" Padding="10,0" FontSize="12" Margin="0,0,6,0">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="&#xE8A5;" FontFamily="{StaticResource Icons}" Margin="0,1,6,0" VerticalAlignment="Center"/>
                    <TextBlock Text="Open log file" VerticalAlignment="Center"/>
                  </StackPanel>
                </Button>
                <Button x:Name="BtnCopyLog" Style="{StaticResource Btn}" MinHeight="28" Padding="10,0" FontSize="12">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="&#xE8C8;" FontFamily="{StaticResource Icons}" Margin="0,1,6,0" VerticalAlignment="Center"/>
                    <TextBlock Text="Copy" VerticalAlignment="Center"/>
                  </StackPanel>
                </Button>
              </StackPanel>
            </Grid>
            <Border Grid.Row="1" Background="#FF181818" CornerRadius="6" BorderBrush="{StaticResource Line}" BorderThickness="1">
              <TextBox x:Name="TxtConsole" Background="Transparent" Foreground="{StaticResource Fg1}"
                       BorderThickness="0" IsReadOnly="True" AcceptsReturn="True" TextWrapping="NoWrap"
                       FontFamily="Cascadia Mono, Consolas, Courier New" FontSize="12" Padding="10,8"
                       SelectionBrush="{StaticResource Accent}"
                       VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
            </Border>
          </Grid>
        </Border>
      </Grid>
    </Grid>

    <!-- Footer: status, progress and the main actions -->
    <Border Grid.Row="1" Background="#FF1A1A1A" BorderBrush="{StaticResource Line}" BorderThickness="0,1,0,0" Padding="24,12,24,14">
      <Grid>
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <ProgressBar x:Name="Bar" Grid.Row="0" Style="{StaticResource Bar}" Minimum="0" Maximum="100" Value="0" Margin="0,0,0,12"/>
        <Grid Grid.Row="1">
          <TextBlock x:Name="TxtStatus" Foreground="{StaticResource Muted}" FontSize="13" VerticalAlignment="Center"
                     TextTrimming="CharacterEllipsis" Margin="0,0,420,0" Text="Ready"/>
          <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="BtnOpenOut" Style="{StaticResource Btn}" Margin="0,0,8,0" MinHeight="38">
              <StackPanel Orientation="Horizontal">
                <TextBlock Text="&#xED25;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
                <TextBlock Text="Open output folder" VerticalAlignment="Center"/>
              </StackPanel>
            </Button>
            <Button x:Name="BtnCancel" Content="Cancel" Style="{StaticResource Btn}" Margin="0,0,8,0" MinHeight="38" IsEnabled="False"/>
            <Button x:Name="BtnStart" Style="{StaticResource BtnPrimary}">
              <StackPanel Orientation="Horizontal">
                <TextBlock Text="&#xE768;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
                <TextBlock Text="Start" VerticalAlignment="Center"/>
              </StackPanel>
            </Button>
          </StackPanel>
        </Grid>
      </Grid>
    </Border>
  </Grid>
</Window>
'@

$reader = [System.Xml.XmlNodeReader]::new([xml]$Xaml)
$window = [Windows.Markup.XamlReader]::Load($reader)

$ui = @{}
foreach ($n in 'TxtSource', 'TxtOutput', 'TxtLog', 'TxtWork', 'TxtSplitSize', 'TxtConsole', 'TxtStatus',
    'TxtSourceInfo', 'TxtAdmin', 'TxtAdk', 'BadgeAdmin', 'BadgeAdk', 'ChkClean', 'ChkHash', 'Bar', 'StepList',
    'BtnBrowseSource', 'BtnBrowseOutput', 'BtnBrowseLog', 'BtnBrowseWork', 'BtnStart', 'BtnCancel',
    'BtnAdk', 'BtnOpenOut', 'BtnOpenLog', 'BtnCopyLog',
    'CmbUsb', 'BtnRefreshUsb', 'TxtMedia', 'BtnBrowseMedia', 'ChkNtfs', 'TxtUsbPlan',
    'ChkUsbAfterSplit', 'BtnPrepUsb', 'AdkBanner', 'BtnDownload', 'BtnCustomize', 'TxtCustomSummary') {
    $ui[$n] = $window.FindName($n)
}

$brush = {
    param($hex)
    [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($hex))
}
# Same Windows 11 dark palette as the XAML resources.
$C = @{
    Fg0 = & $brush '#FFFFFF'; Fg1 = & $brush '#D0D0D0'; Muted = & $brush '#9D9D9D'
    Accent = & $brush '#4CC2FF'; Ok = & $brush '#6CCB5F'; Warn = & $brush '#FCE100'
    Err = & $brush '#FF99A4'; Bg2 = & $brush '#1F1F1F'
}

# Dark title bar to match the window (Windows 10 20H1+ / Windows 11; ignored elsewhere).
if (-not ('WinMediaBuilder.Dwm' -as [type])) {
    try {
        Add-Type -Namespace WinMediaBuilder -Name Dwm -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("dwmapi.dll")]
public static extern int DwmSetWindowAttribute(System.IntPtr hwnd, int attr, ref int value, int size);
'@
    }
    catch { }
}
function Set-WimDarkTitleBar {
    param($Win)
    try {
        $h = [System.Windows.Interop.WindowInteropHelper]::new($Win).Handle
        $on = 1
        # Immersive dark mode: attribute 20 on Windows 10 20H1+/11, 19 on older builds
        # (Windows 10 1809-1909, Windows Server 2019).
        if ([WinMediaBuilder.Dwm]::DwmSetWindowAttribute($h, 20, [ref]$on, 4) -ne 0) {
            [void][WinMediaBuilder.Dwm]::DwmSetWindowAttribute($h, 19, [ref]$on, 4)
        }
        $caption = 0x00202020                                                          # COLORREF (BGR)
        [void][WinMediaBuilder.Dwm]::DwmSetWindowAttribute($h, 35, [ref]$caption, 4)   # caption colour (Windows 11)
    }
    catch { }
}
$window.Add_SourceInitialized({ Set-WimDarkTitleBar $window })

# ---- step rows ------------------------------------------------------------
# The split pipeline and the USB pipeline have different step sets, so the list is
# rebuilt per run rather than being fixed at startup.
$script:StepRows = @()

function Set-StepPlan {
    param([Parameter(Mandatory)][string[]]$Names)

    $ui.StepList.Items.Clear()
    $script:StepRows = @()

    foreach ($name in $Names) {
        $row = [Windows.Controls.Grid]::new()
        $row.Margin = '0,0,0,11'
        $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = 'Auto'
        $c2 = [Windows.Controls.ColumnDefinition]::new()
        $row.ColumnDefinitions.Add($c1); $row.ColumnDefinitions.Add($c2)

        $glyph = [Windows.Controls.TextBlock]::new()
        $glyph.Text = [char]0x25CB   # hollow circle
        $glyph.FontSize = 13
        $glyph.Width = 22
        $glyph.Foreground = $C.Muted
        $glyph.VerticalAlignment = 'Center'
        [Windows.Controls.Grid]::SetColumn($glyph, 0)

        $text = [Windows.Controls.TextBlock]::new()
        $text.Text = $name
        $text.FontSize = 12.5
        $text.TextWrapping = 'Wrap'
        $text.Foreground = $C.Muted
        $text.VerticalAlignment = 'Center'
        [Windows.Controls.Grid]::SetColumn($text, 1)

        $row.Children.Add($glyph) | Out-Null
        $row.Children.Add($text) | Out-Null
        $ui.StepList.Items.Add($row) | Out-Null
        $script:StepRows += , @{ Glyph = $glyph; Text = $text; Base = $name }
    }
}

function Set-StepVisual {
    param([int]$Index, [string]$State, [string]$Detail = '')
    if ($Index -lt 0 -or $Index -ge $script:StepRows.Count) { return }
    $r = $script:StepRows[$Index]
    switch ($State) {
        'Pending' { $r.Glyph.Text = [char]0x25CB; $r.Glyph.Foreground = $C.Muted;  $r.Text.Foreground = $C.Muted }
        'Running' { $r.Glyph.Text = [char]0x25D0; $r.Glyph.Foreground = $C.Accent; $r.Text.Foreground = $C.Fg0 }
        'Done'    { $r.Glyph.Text = [char]0x2714; $r.Glyph.Foreground = $C.Ok;     $r.Text.Foreground = $C.Fg1 }
        'Failed'  { $r.Glyph.Text = [char]0x2716; $r.Glyph.Foreground = $C.Err;    $r.Text.Foreground = $C.Err }
        'Skipped' { $r.Glyph.Text = [char]0x2013; $r.Glyph.Foreground = $C.Muted;  $r.Text.Foreground = $C.Muted }
    }
    $r.Text.Text = if ($Detail) { "$($r.Base)  -  $Detail" } else { $r.Base }
}

# ---- USB disk list --------------------------------------------------------
function Update-UsbList {
    $previous = if ($ui.CmbUsb.SelectedItem) { $ui.CmbUsb.SelectedItem.Number } else { $null }
    $ui.CmbUsb.Items.Clear()

    $disks = @(Get-WimUsbDisk)
    foreach ($d in $disks) { $null = $ui.CmbUsb.Items.Add($d) }
    $ui.CmbUsb.DisplayMemberPath = 'Display'

    if ($disks.Count -eq 0) {
        $ui.TxtUsbPlan.Text = 'No removable USB disks found. Plug one in and press Refresh.'
        $ui.TxtUsbPlan.Foreground = $C.Muted
        $ui.BtnPrepUsb.IsEnabled = $false
        $ui.ChkUsbAfterSplit.IsChecked = $false
        $ui.ChkUsbAfterSplit.IsEnabled = $false
        return
    }

    $ui.BtnPrepUsb.IsEnabled = $true
    $ui.ChkUsbAfterSplit.IsEnabled = $true
    $match = $disks | Where-Object { $_.Number -eq $previous } | Select-Object -First 1
    $ui.CmbUsb.SelectedItem = if ($match) { $match } else { $disks[0] }
    Update-UsbPlan
}

function Update-UsbPlan {
    $d = $ui.CmbUsb.SelectedItem
    if (-not $d) { return }

    $totalMB = [int]([Math]::Floor($d.SizeBytes / 1MB))
    $bootMB  = [Math]::Min($script:Fat32MaxMB, $totalMB - 8)
    $restMB  = $totalMB - $bootMB - 8
    $ntfs    = [bool]$ui.ChkNtfs.IsChecked -and $restMB -gt 1024

    $plan = "Disk $($d.Number) will be WIPED. Partition 1: FAT32 $(Format-WimSize ($bootMB * 1MB)), active, bootable."
    if ($ntfs) { $plan += " Partition 2: NTFS $(Format-WimSize ($restMB * 1MB))." }
    elseif ($restMB -gt 1024) { $plan += " $(Format-WimSize ($restMB * 1MB)) will be left unallocated." }
    $ui.TxtUsbPlan.Text = $plan
    $ui.TxtUsbPlan.Foreground = $C.Warn
}

# ---- console --------------------------------------------------------------
$script:ConsoleBuffer = [System.Text.StringBuilder]::new()

function Add-ConsoleText {
    param([string]$Text)
    $null = $script:ConsoleBuffer.AppendLine($Text)
    # Keep the control light on very long runs.
    if ($script:ConsoleBuffer.Length -gt 400000) {
        $s = $script:ConsoleBuffer.ToString()
        $null = $script:ConsoleBuffer.Clear()
        $null = $script:ConsoleBuffer.Append($s.Substring($s.Length - 200000))
    }
}

# ---- shared state ---------------------------------------------------------
$sync = [hashtable]::Synchronized(@{
        Queue   = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
        Cancel  = $false
        Running = $false
        Result  = $null
    })

$script:WimQueue = $sync.Queue
$script:PsInstance     = $null
$script:RunspaceRef    = $null
$script:Handle         = $null
$script:LastOutput     = ''
$script:CurrentJobKind = 'Split'
$script:WimLogPath     = $null
$script:LastMediaRoot  = ''
$script:PendingUsb     = $null

# ---- helpers --------------------------------------------------------------
function Select-FolderDialog {
    param([string]$Description, [string]$Initial)
    $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
    $dlg.Description = $Description
    $dlg.ShowNewFolderButton = $true
    if ($Initial -and (Test-Path -LiteralPath $Initial)) { $dlg.SelectedPath = $Initial }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
    return $null
}

function Set-UiBusy {
    param([bool]$Busy)
    foreach ($n in 'BtnStart', 'BtnBrowseSource', 'BtnBrowseOutput', 'BtnBrowseLog', 'BtnBrowseWork',
        'BtnAdk', 'TxtSource', 'TxtOutput', 'TxtLog', 'TxtWork', 'TxtSplitSize', 'ChkClean', 'ChkHash',
        'CmbUsb', 'BtnRefreshUsb', 'TxtMedia', 'BtnBrowseMedia', 'ChkNtfs', 'ChkUsbAfterSplit', 'BtnPrepUsb',
        'BtnDownload', 'BtnCustomize') {
        $ui[$n].IsEnabled = -not $Busy
    }
    $ui.BtnCancel.IsEnabled = $Busy
}

function Update-Badges {
    $isAdmin = Test-WimElevated
    $ui.TxtAdmin.Text = if ($isAdmin) { 'Administrator' } else { 'Not elevated' }
    $ui.TxtAdmin.Foreground = if ($isAdmin) { $C.Ok } else { $C.Warn }

    $osc = Get-WimOscdimgPath
    $ui.TxtAdk.Text = if ($osc) { 'ADK ready' } else { 'ADK missing' }
    $ui.TxtAdk.Foreground = if ($osc) { $C.Ok } else { $C.Warn }
    # The install button lives in the banner, which only shows while oscdimg.exe is missing.
    $ui.AdkBanner.Visibility = if ($osc) { 'Collapsed' } else { 'Visible' }
}

function Set-SourcePath {
    param([Parameter(Mandatory)][string]$Path)
    $script:DownloadSpec = $null
    $script:SourceImages = $null
    $ui.TxtSource.Text = $Path
    try {
        $f = Get-Item -LiteralPath $Path -ErrorAction Stop
        $ui.TxtSourceInfo.Text = "$($f.Name)  -  $(Format-WimSize $f.Length)  -  modified $($f.LastWriteTime.ToString('yyyy-MM-dd HH:mm')).  Opened read-only, never modified."
    }
    catch { }
}

# ---- customization state -----------------------------------------------------
function New-WimCustomization {
    return @{
        Editions = @(); DriverPaths = @(); DriverPacks = @(); UpdatePaths = @(); DownloadUpdates = $false; DynamicUpdates = $false
        LanguageSources = @(); Languages = @(); DefaultLanguage = ''; Features = @(); AutopilotJson = ''; AutopilotHashScript = $false
    }
}

function ConvertTo-WimCustomization {
    <# Settings come back from JSON as PSCustomObjects; turn them into the job hashtable shape. #>
    param($Saved)
    $cust = New-WimCustomization
    if (-not $Saved) { return $cust }
    foreach ($k in @($cust.Keys)) {
        if ($Saved.PSObject.Properties.Name -contains $k -and $null -ne $Saved.$k) {
            $cust[$k] = if ($cust[$k] -is [array]) { @($Saved.$k) } else { $Saved.$k }
        }
    }
    return $cust
}

function Split-WimList {
    param([string]$Text)
    return @($Text -split '[;,\r\n]+' | ForEach-Object { $_.Trim().Trim('"') } | Where-Object { $_ })
}

function Update-CustomSummary {
    $lines = @(Get-WimJobSummary $script:Custom)
    if ($lines.Count -eq 0) {
        $ui.TxtCustomSummary.Text = 'Nothing chosen. Keep only some editions, add drivers, updates, languages or Autopilot.'
        $ui.TxtCustomSummary.Foreground = $C.Muted
    }
    else {
        $ui.TxtCustomSummary.Text = ($lines | ForEach-Object { $_.Substring(0, 1).ToUpper() + $_.Substring(1) }) -join "   $([char]0x00B7)   "
        $ui.TxtCustomSummary.Foreground = $C.Fg1
    }
}

function Sync-UiQueue {
    <# Engine calls made from the window (catalog look-ups) queue log lines; show them now. #>
    $msg = $null
    while ($sync.Queue.TryDequeue([ref]$msg)) { if ($msg.Kind -eq 'Log') { Add-ConsoleText $msg.Text } }
    $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()
    $ui.TxtConsole.ScrollToEnd()
}

function Get-WimCacheDir { Join-Path ([Environment]::ExpandEnvironmentVariables($ui.TxtWork.Text)) 'Cache' }

# ---- dialogs -------------------------------------------------------------------
$script:XamlResources = [regex]::Match($Xaml, '(?s)<Window\.Resources>.*?</Window\.Resources>').Value

function New-WimDialog {
    param([Parameter(Mandatory)][string]$Body, [Parameter(Mandatory)][string]$Title, [int]$Width = 760, [int]$Height = 0)
    $sizing = if ($Height) { "Height=`"$Height`"" } else { 'SizeToContent="Height"' }
    $x = '<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" ' +
         "Title=`"$Title`" Width=`"$Width`" $sizing WindowStartupLocation=`"CenterOwner`" ShowInTaskbar=`"False`" " +
         'Background="#FF202020" Foreground="#FFFFFFFF" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" ' +
         'TextOptions.TextFormattingMode="Display" UseLayoutRounding="True">' + "`n" +
         $script:XamlResources.Replace('<Window.Resources>', '<Window.Resources>').Replace('</Window.Resources>', '</Window.Resources>') + "`n" +
         $Body + "`n</Window>"
    $w = [Windows.Markup.XamlReader]::Load([System.Xml.XmlNodeReader]::new([xml]$x))
    if ($window.IsLoaded) { $w.Owner = $window }
    $w.Add_SourceInitialized({ param($s) Set-WimDarkTitleBar $s })
    return $w
}

$script:DownloadXaml = @'
<Grid Margin="24,20,24,20">
  <Grid.RowDefinitions>
    <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
  </Grid.RowDefinitions>
  <StackPanel Grid.Row="0" Margin="0,0,0,16">
    <TextBlock Text="Download Windows from Microsoft" FontSize="20" FontWeight="SemiBold"/>
    <TextBlock Style="{StaticResource CardHint}" Margin="0,6,0,0" FontSize="12.5"
               Text="The official ESD file from Microsoft's Media Creation Tool catalog. It is downloaded during the run, checked against Microsoft's SHA1, kept in the cache for next time, and turned into normal installation media."/>
  </StackPanel>
  <Grid Grid.Row="1">
    <Grid.ColumnDefinitions><ColumnDefinition Width="120"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock Grid.Row="0" Text="Windows" Style="{StaticResource FieldLabel}" Margin="0,0,12,10"/>
    <ComboBox x:Name="CmbProduct" Grid.Row="0" Grid.Column="1" Style="{StaticResource DarkCombo}" Margin="0,0,0,10"/>
    <TextBlock Grid.Row="1" Text="Language" Style="{StaticResource FieldLabel}" Margin="0,0,12,10"/>
    <ComboBox x:Name="CmbLang" Grid.Row="1" Grid.Column="1" Style="{StaticResource DarkCombo}" Margin="0,0,0,10"/>
    <TextBlock Grid.Row="2" Text="Architecture" Style="{StaticResource FieldLabel}" Margin="0,0,12,10"/>
    <ComboBox x:Name="CmbArch" Grid.Row="2" Grid.Column="1" Style="{StaticResource DarkCombo}" Margin="0,0,0,10"/>
    <TextBlock Grid.Row="3" Text="Editions" Style="{StaticResource FieldLabel}"/>
    <ComboBox x:Name="CmbType" Grid.Row="3" Grid.Column="1" Style="{StaticResource DarkCombo}"/>
  </Grid>
  <Border Grid.Row="2" CornerRadius="6" Padding="12,10" Margin="0,16,0,0" Background="{StaticResource Bg1}"
          BorderBrush="{StaticResource Line}" BorderThickness="1">
    <TextBlock x:Name="TxtDlInfo" Foreground="{StaticResource Fg1}" TextWrapping="Wrap" FontSize="12.5"/>
  </Border>
  <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,20,0,0">
    <Button x:Name="BtnDlCancel" Content="Cancel" Style="{StaticResource Btn}" Margin="0,0,8,0" IsCancel="True"/>
    <Button x:Name="BtnDlUse" Style="{StaticResource BtnPrimary}" IsDefault="True">
      <StackPanel Orientation="Horizontal">
        <TextBlock Text="&#xE896;" FontFamily="{StaticResource Icons}" Margin="0,1,8,0" VerticalAlignment="Center"/>
        <TextBlock Text="Use this download" VerticalAlignment="Center"/>
      </StackPanel>
    </Button>
  </StackPanel>
</Grid>
'@

function Show-DownloadDialog {
    param([switch]$NoShow)   # -NoShow: build and fill the dialog, return it without showing (screenshot test)
    $cache = Get-WimCacheDir
    $catalogs = @{}
    $window.Cursor = [Windows.Input.Cursors]::Wait
    try {
        foreach ($p in $script:WindowsCatalogs.Keys) { $catalogs[$p] = @(Get-WimWindowsCatalog -Product $p -CacheDir $cache) }
    }
    catch {
        [void][System.Windows.MessageBox]::Show("Could not read Microsoft's catalog:`n`n$($_.Exception.Message)", 'Download Windows', 'OK', 'Error')
        return
    }
    finally { $window.Cursor = $null; Sync-UiQueue }

    $d = New-WimDialog -Title 'Download Windows' -Width 600 -Body $script:DownloadXaml
    $ctl = @{}
    foreach ($n in 'CmbProduct', 'CmbLang', 'CmbArch', 'CmbType', 'TxtDlInfo', 'BtnDlUse') { $ctl[$n] = $d.FindName($n) }
    $typeText = @{
        'Business' = 'Business - Enterprise, Pro, Education (volume license)'
        'Consumer' = 'Consumer - Home, Pro, Education (retail)'
    }
    foreach ($p in $catalogs.Keys | Sort-Object -Descending) { $null = $ctl.CmbProduct.Items.Add($p) }
    foreach ($a in 'x64', 'ARM64') { $null = $ctl.CmbArch.Items.Add($a) }
    foreach ($t in 'Business', 'Consumer') { $null = $ctl.CmbType.Items.Add($typeText[$t]) }
    $prev = $script:DownloadSpec
    $state = @{ Entry = $null }

    $refresh = {
        $prod = [string]$ctl.CmbProduct.SelectedItem
        if (-not $prod) { return }
        $curLang = if ($ctl.CmbLang.SelectedItem) { ([string]$ctl.CmbLang.SelectedItem -replace '^.*\((.+)\)$', '$1') } elseif ($prev) { $prev.LanguageCode } else { 'en-us' }
        if ($ctl.CmbLang.Tag -ne $prod) {
            $ctl.CmbLang.Items.Clear()
            foreach ($l in ($catalogs[$prod] | Sort-Object Language -Unique | Sort-Object Language)) { $null = $ctl.CmbLang.Items.Add("$($l.Language) ($($l.LanguageCode))") }
            $ctl.CmbLang.Tag = $prod
            $pick = $ctl.CmbLang.Items | Where-Object { $_ -like "*($curLang)" } | Select-Object -First 1
            $ctl.CmbLang.SelectedItem = if ($pick) { $pick } else { $ctl.CmbLang.Items | Where-Object { $_ -like '*(en-us)' } | Select-Object -First 1 }
        }
        $lang = ([string]$ctl.CmbLang.SelectedItem -replace '^.*\((.+)\)$', '$1')
        $type = if ([string]$ctl.CmbType.SelectedItem -like 'Consumer*') { 'Consumer' } else { 'Business' }
        $e = $catalogs[$prod] | Where-Object { $_.LanguageCode -eq $lang -and $_.Architecture -eq [string]$ctl.CmbArch.SelectedItem -and $_.Type -eq $type } | Select-Object -First 1
        $state.Entry = $e
        if ($e) {
            $ctl.TxtDlInfo.Text = "$($e.Product), build $($e.Build), $($e.Language), $($e.Architecture)`nDownload size $(Format-WimSize $e.Size). The run needs about $(Format-WimSize ($e.Size * 3.5)) free in the work and output folders.`nMicrosoft's catalog holds the release build. Tick 'latest cumulative update' under Customize to bring it fully up to date."
            $ctl.BtnDlUse.IsEnabled = $true
        }
        else {
            $ctl.TxtDlInfo.Text = 'Microsoft has no download for this combination.'
            $ctl.BtnDlUse.IsEnabled = $false
        }
    }
    $ctl.CmbProduct.SelectedItem = if ($prev) { $prev.Product } else { 'Windows 11' }
    $ctl.CmbArch.SelectedItem = if ($prev) { $prev.Architecture } else { 'x64' }
    $ctl.CmbType.SelectedItem = $typeText[$(if ($prev) { $prev.Type } else { 'Business' })]
    & $refresh
    foreach ($cb in 'CmbProduct', 'CmbLang', 'CmbArch', 'CmbType') { $ctl[$cb].Add_SelectionChanged({ & $refresh }.GetNewClosure()) }
    $ctl.BtnDlUse.Add_Click({ $d.DialogResult = $true })
    if ($NoShow) { return $d }

    if ($d.ShowDialog() -and $state.Entry) {
        $e = $state.Entry
        $script:DownloadSpec = $e
        $script:SourceImages = $null
        Set-DownloadSourceText
    }
}

function Set-DownloadSourceText {
    $e = $script:DownloadSpec
    $script:SettingSource = $true
    $ui.TxtSource.Text = "Microsoft download: $($e.Product) $($e.Build) $($e.Type), $($e.LanguageCode), $($e.Architecture)"
    $script:SettingSource = $false
    $ui.TxtSourceInfo.Text = "$(Format-WimSize $e.Size) ESD from Microsoft, downloaded during the run and checked against Microsoft's SHA1. Kept in the cache for next time."
}

$script:CustomizeXaml = @'
<Grid>
  <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <ScrollViewer Grid.Row="0" VerticalScrollBarVisibility="Auto">
    <StackPanel Margin="24,20,24,8">
      <TextBlock Text="Customize Windows" FontSize="20" FontWeight="SemiBold"/>
      <TextBlock Style="{StaticResource CardHint}" Margin="0,4,0,16" FontSize="12.5"
                 Text="Everything here is optional and is built into the new ISO and USB stick. The source file is never changed."/>

      <!-- Editions -->
      <Border Style="{StaticResource Card}">
        <StackPanel>
          <Grid>
            <TextBlock Text="Editions" Style="{StaticResource SectionTitle}"/>
            <Button x:Name="BtnReadEditions" HorizontalAlignment="Right" Style="{StaticResource Btn}" MinHeight="28" Padding="10,0" FontSize="12">
              <StackPanel Orientation="Horizontal">
                <TextBlock Text="&#xE72C;" FontFamily="{StaticResource Icons}" Margin="0,1,6,0" VerticalAlignment="Center"/>
                <TextBlock Text="Read editions from the source" VerticalAlignment="Center"/>
              </StackPanel>
            </Button>
          </Grid>
          <TextBlock Style="{StaticResource CardHint}" Margin="0,0,0,10"
                     Text="Tick the editions to keep. None ticked keeps all. Fewer editions make a smaller image that often fits on FAT32 without splitting."/>
          <WrapPanel x:Name="EditionPanel"/>
        </StackPanel>
      </Border>

      <!-- Drivers -->
      <Border Style="{StaticResource Card}">
        <StackPanel>
          <TextBlock Text="Drivers" Style="{StaticResource SectionTitle}"/>
          <TextBlock Style="{StaticResource CardHint}" Margin="0,0,0,10"
                     Text="Added to Windows and to the installer (boot.wim), so Setup can see the disk and network."/>
          <Grid Margin="0,0,0,12">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDriverPaths" Style="{StaticResource Field}" Tag="Folders with .inf drivers (separate several with ;)"/>
            <Button x:Name="BtnBrowseDrivers" Grid.Column="1" Content="&#xED25;" ToolTip="Add a folder" Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
          </Grid>
          <TextBlock Text="Download a driver pack from Dell, HP or Lenovo" Foreground="{StaticResource Fg1}" Margin="0,0,0,6"/>
          <Grid Margin="0,0,0,6">
            <Grid.ColumnDefinitions><ColumnDefinition Width="130"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <ComboBox x:Name="CmbVendor" Style="{StaticResource DarkCombo}"/>
            <TextBox x:Name="TxtDriverQuery" Grid.Column="1" Style="{StaticResource Field}" Margin="8,0,0,0" Tag="Model, for example EliteBook 840 G10 or Latitude 7440"/>
            <Button x:Name="BtnDriverSearch" Grid.Column="2" Style="{StaticResource Btn}" Margin="8,0,0,0" IsDefault="True">
              <StackPanel Orientation="Horizontal">
                <TextBlock Text="&#xE721;" FontFamily="{StaticResource Icons}" Margin="0,1,6,0" VerticalAlignment="Center"/>
                <TextBlock Text="Search" VerticalAlignment="Center"/>
              </StackPanel>
            </Button>
          </Grid>
          <TextBlock x:Name="TxtDriverTarget" Style="{StaticResource CardHint}" Margin="2,0,0,6"/>
          <ListBox x:Name="LstDriverResults" Style="{StaticResource DarkList}" Height="120"/>
          <Grid Margin="0,8,0,8">
            <TextBlock Text="Chosen driver packs" Foreground="{StaticResource Fg1}" VerticalAlignment="Center"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
              <Button x:Name="BtnDriverAdd" Content="Add selected" Style="{StaticResource Btn}" MinHeight="28" Padding="10,0" FontSize="12" Margin="0,0,6,0"/>
              <Button x:Name="BtnDriverRemove" Content="Remove" Style="{StaticResource Btn}" MinHeight="28" Padding="10,0" FontSize="12"/>
            </StackPanel>
          </Grid>
          <ListBox x:Name="LstDriverPacks" Style="{StaticResource DarkList}" Height="64"/>
        </StackPanel>
      </Border>

      <!-- Updates -->
      <Border Style="{StaticResource Card}">
        <StackPanel>
          <TextBlock Text="Windows updates" Style="{StaticResource SectionTitle}"/>
          <TextBlock Style="{StaticResource CardHint}" Margin="0,0,0,10"
                     Text="Found in the Microsoft Update Catalog for the exact Windows version in the image. Installing takes 10-30 minutes per edition."/>
          <CheckBox x:Name="ChkLcu" Style="{StaticResource Chk}" Margin="0,0,0,8" Content="Download and install the latest cumulative update"/>
          <CheckBox x:Name="ChkDu" Style="{StaticResource Chk}" Margin="0,0,0,12" Content="Also update the recovery environment and Setup (Safe OS and Setup dynamic updates)"/>
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtUpdatePaths" Style="{StaticResource Field}" Tag="Or your own .msu / .cab files: a folder (subfolders SafeOS and Setup are used for those)"/>
            <Button x:Name="BtnBrowseUpdates" Grid.Column="1" Content="&#xED25;" ToolTip="Choose folder" Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
          </Grid>
        </StackPanel>
      </Border>

      <!-- Languages and features -->
      <Border Style="{StaticResource Card}">
        <StackPanel>
          <TextBlock Text="Languages and features" Style="{StaticResource SectionTitle}"/>
          <TextBlock Style="{StaticResource CardHint}" Margin="0,0,0,10"
                     Text="Languages and most features come from Microsoft's &quot;Languages and Optional Features&quot; ISO (Microsoft 365 admin center, Visual Studio subscriptions or VLSC). .NET Framework 3.5 (NetFx3) comes from the Windows media itself."/>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="130"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBlock Text="ISO or folder" Style="{StaticResource FieldLabel}"/>
            <TextBox x:Name="TxtLangSource" Grid.Column="1" Style="{StaticResource Field}" Tag="Languages and Optional Features ISO, or a folder with its files"/>
            <Button x:Name="BtnBrowseLang" Grid.Column="2" Content="&#xED25;" ToolTip="Choose the ISO" Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
          </Grid>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="130"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="120"/></Grid.ColumnDefinitions>
            <TextBlock Text="Add languages" Style="{StaticResource FieldLabel}"/>
            <TextBox x:Name="TxtLanguages" Grid.Column="1" Style="{StaticResource Field}" Tag="da-DK, nb-NO"/>
            <TextBlock Grid.Column="2" Text="Default" Style="{StaticResource FieldLabel}" Margin="14,0,10,0"/>
            <TextBox x:Name="TxtDefaultLang" Grid.Column="3" Style="{StaticResource Field}" Tag="da-DK"/>
          </Grid>
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="130"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
            <TextBlock Text="Features" Style="{StaticResource FieldLabel}"/>
            <TextBox x:Name="TxtFeatures" Grid.Column="1" Style="{StaticResource Field}" Tag="NetFx3, Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0"/>
          </Grid>
        </StackPanel>
      </Border>

      <!-- Autopilot -->
      <Border Style="{StaticResource Card}">
        <StackPanel>
          <TextBlock Text="Windows Autopilot" Style="{StaticResource SectionTitle}"/>
          <TextBlock Style="{StaticResource CardHint}" Margin="0,0,0,10"
                     Text="A profile JSON makes devices register with your tenant during OOBE without being imported first. Export it with Get-AutopilotProfile | ConvertTo-AutopilotConfigurationJSON."/>
          <Grid Margin="0,0,0,10">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtAutopilotJson" Style="{StaticResource Field}" Tag="AutopilotConfigurationFile.json"/>
            <Button x:Name="BtnBrowseAutopilot" Grid.Column="1" Content="&#xED25;" ToolTip="Choose the JSON file" Style="{StaticResource BtnIcon}" Margin="8,0,0,0"/>
          </Grid>
          <CheckBox x:Name="ChkHashScript" Style="{StaticResource Chk}" Margin="0"
                    Content="Put a hardware hash script on the media (Autopilot\Get-HardwareHash.cmd, run with Shift+F10 in OOBE)"/>
        </StackPanel>
      </Border>
    </StackPanel>
  </ScrollViewer>

  <Border Grid.Row="1" Background="#FF1A1A1A" BorderBrush="{StaticResource Line}" BorderThickness="0,1,0,0" Padding="24,12">
    <Grid>
      <Button x:Name="BtnClearCustom" Content="Clear all" Style="{StaticResource Btn}" HorizontalAlignment="Left"/>
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
        <Button x:Name="BtnCustomCancel" Content="Cancel" Style="{StaticResource Btn}" Margin="0,0,8,0" IsCancel="True"/>
        <Button x:Name="BtnCustomSave" Content="Save" Style="{StaticResource BtnPrimary}"/>
      </StackPanel>
    </Grid>
  </Border>
</Grid>
'@

# Common edition IDs, offered when the real list is not known yet (a download, or not read).
$script:CommonEditions = [ordered]@{
    Professional = 'Pro'; Enterprise = 'Enterprise'; Education = 'Education'; Core = 'Home'
    ProfessionalWorkstation = 'Pro for Workstations'; ProfessionalEducation = 'Pro Education'
}

function Show-CustomizeDialog {
    param([switch]$NoShow)   # -NoShow: build and fill the dialog, return it without showing (screenshot test)
    $d = New-WimDialog -Title 'Customize Windows' -Width 840 -Height ([Math]::Min(900, [System.Windows.SystemParameters]::WorkArea.Height - 40)) -Body $script:CustomizeXaml
    $ctl = @{}
    foreach ($n in 'BtnReadEditions', 'EditionPanel', 'TxtDriverPaths', 'BtnBrowseDrivers', 'CmbVendor', 'TxtDriverQuery', 'BtnDriverSearch',
        'TxtDriverTarget', 'LstDriverResults', 'BtnDriverAdd', 'BtnDriverRemove', 'LstDriverPacks', 'ChkLcu', 'ChkDu', 'TxtUpdatePaths',
        'BtnBrowseUpdates', 'TxtLangSource', 'BtnBrowseLang', 'TxtLanguages', 'TxtDefaultLang', 'TxtFeatures', 'TxtAutopilotJson',
        'BtnBrowseAutopilot', 'ChkHashScript', 'BtnClearCustom', 'BtnCustomSave') {
        $ctl[$n] = $d.FindName($n)
    }
    $cur = $script:Custom
    $st = @{ Results = @(); Packs = [System.Collections.Generic.List[object]]::new() }
    foreach ($p in @($cur.DriverPacks | Where-Object { $_ })) { $st.Packs.Add($p) }

    $setEditions = {
        param($items, $checked)   # items: ordered @{ Id = Label }
        $ctl.EditionPanel.Children.Clear()
        foreach ($k in $items.Keys) {
            $cb = [Windows.Controls.CheckBox]::new()
            $cb.Style = $d.FindResource('Chk')
            $cb.Margin = '0,0,24,8'
            $cb.Content = $items[$k]
            $cb.Tag = $k
            $cb.IsChecked = $k -in $checked
            $null = $ctl.EditionPanel.Children.Add($cb)
        }
    }
    $editionItems = [ordered]@{}
    if ($script:SourceImages) { foreach ($im in $script:SourceImages) { if (-not $editionItems.Contains($im.EditionId)) { $editionItems[$im.EditionId] = $im.Name } } }
    else { foreach ($k in $script:CommonEditions.Keys) { $editionItems[$k] = $script:CommonEditions[$k] } }
    foreach ($e in @($cur.Editions)) { if ($e -and -not $editionItems.Contains($e)) { $editionItems[$e] = $e } }
    & $setEditions $editionItems @($cur.Editions)

    $refreshPacks = {
        $ctl.LstDriverPacks.Items.Clear()
        foreach ($p in $st.Packs) { $null = $ctl.LstDriverPacks.Items.Add("$($p.Model)  -  $($p.Os), $($p.Date)") }
    }
    & $refreshPacks
    $target = if ($script:DownloadSpec) { Get-WimDriverTarget -Build $script:DownloadSpec.Build }
              elseif ($script:SourceImages) { Get-WimDriverTarget -Build $script:SourceImages[0].Version }
              else { @{ Windows = 11; Release = '24H2' } }
    $ctl.TxtDriverTarget.Text = "Packs for Windows $($target.Windows) $($target.Release)$(if (-not ($script:DownloadSpec -or $script:SourceImages)) { ' (read the editions first to match the source exactly)' })"
    foreach ($v in 'All vendors', 'Dell', 'HP', 'Lenovo') { $null = $ctl.CmbVendor.Items.Add($v) }
    $ctl.CmbVendor.SelectedIndex = 0

    $ctl.TxtDriverPaths.Text = @($cur.DriverPaths) -join '; '
    $ctl.ChkLcu.IsChecked = [bool]$cur.DownloadUpdates
    $ctl.ChkDu.IsChecked = [bool]$cur.DynamicUpdates
    $ctl.TxtUpdatePaths.Text = @($cur.UpdatePaths) -join '; '
    $ctl.TxtLangSource.Text = @($cur.LanguageSources) -join '; '
    $ctl.TxtLanguages.Text = @($cur.Languages) -join ', '
    $ctl.TxtDefaultLang.Text = "$($cur.DefaultLanguage)"
    $ctl.TxtFeatures.Text = @($cur.Features) -join ', '
    $ctl.TxtAutopilotJson.Text = "$($cur.AutopilotJson)"
    $ctl.ChkHashScript.IsChecked = [bool]$cur.AutopilotHashScript

    $ctl.BtnReadEditions.Add_Click({
            if ($script:DownloadSpec) {
                [void][System.Windows.MessageBox]::Show("The exact editions of a download are only known after it has been downloaded. Tick the ones you want from the list; editions that are not in the download are skipped.", 'Editions', 'OK', 'Information')
                return
            }
            $src = $ui.TxtSource.Text.Trim('"', ' ')
            if (-not $src -or -not (Test-Path -LiteralPath $src -PathType Leaf)) {
                [void][System.Windows.MessageBox]::Show('Choose a Windows ISO, WIM or ESD in step 1 first.', 'Editions', 'OK', 'Warning'); return
            }
            $d.Cursor = [Windows.Input.Cursors]::Wait
            try {
                $script:SourceImages = @(Get-WimSourceImages -SourcePath $src)
                $items = [ordered]@{}
                foreach ($im in $script:SourceImages) { if (-not $items.Contains($im.EditionId)) { $items[$im.EditionId] = $im.Name } }
                $checked = @($ctl.EditionPanel.Children | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
                & $setEditions $items $checked
                $t = Get-WimDriverTarget -Build $script:SourceImages[0].Version
                $ctl.TxtDriverTarget.Text = "Packs for Windows $($t.Windows) $($t.Release)"
            }
            catch { [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Could not read the editions', 'OK', 'Error') }
            finally { $d.Cursor = $null }
        })

    $ctl.BtnBrowseDrivers.Add_Click({
            $p = Select-FolderDialog 'Folder with .inf drivers' ''
            if ($p) { $ctl.TxtDriverPaths.Text = (@(Split-WimList $ctl.TxtDriverPaths.Text) + $p) -join '; ' }
        })
    $ctl.BtnDriverSearch.Add_Click({
            $q = $ctl.TxtDriverQuery.Text.Trim()
            if (-not $q) { return }
            $vendor = if ($ctl.CmbVendor.SelectedIndex -le 0) { 'All' } else { [string]$ctl.CmbVendor.SelectedItem }
            $t = if ($script:DownloadSpec) { Get-WimDriverTarget -Build $script:DownloadSpec.Build }
                 elseif ($script:SourceImages) { Get-WimDriverTarget -Build $script:SourceImages[0].Version }
                 else { @{ Windows = 11; Release = '24H2' } }
            $d.Cursor = [Windows.Input.Cursors]::Wait
            try {
                $st.Results = @(Find-WimDriverPack -Query $q -Vendor $vendor -WindowsVersion $t.Windows -Release $t.Release -CacheDir (Get-WimCacheDir))
                $ctl.LstDriverResults.Items.Clear()
                foreach ($r in $st.Results) {
                    $size = if ($r.Size) { ", $(Format-WimSize $r.Size)" } else { '' }
                    $null = $ctl.LstDriverResults.Items.Add("$($r.Model)  -  $($r.Os), $($r.Date)$size")
                }
                if ($st.Results.Count -eq 0) { $null = $ctl.LstDriverResults.Items.Add('No driver packs found. Try fewer words, for example just "840 G10". Surface: download the MSI from Microsoft and add the folder above.') }
                elseif ($st.Results.Count -eq 1) { $ctl.LstDriverResults.SelectedIndex = 0 }
            }
            catch { [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Driver search failed', 'OK', 'Error') }
            finally { $d.Cursor = $null }
        })
    $ctl.LstDriverResults.Add_MouseDoubleClick({ $ctl.BtnDriverAdd.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) })
    $ctl.BtnDriverAdd.Add_Click({
            $i = $ctl.LstDriverResults.SelectedIndex
            if ($i -lt 0 -or $i -ge @($st.Results).Count) { return }
            $p = $st.Results[$i]
            if (-not ($st.Packs | Where-Object { $_.Url -eq $p.Url })) { $st.Packs.Add($p); & $refreshPacks }
        })
    $ctl.BtnDriverRemove.Add_Click({
            $i = $ctl.LstDriverPacks.SelectedIndex
            if ($i -ge 0) { $st.Packs.RemoveAt($i); & $refreshPacks }
        })
    $ctl.BtnBrowseUpdates.Add_Click({ $p = Select-FolderDialog 'Folder with .msu / .cab updates' ''; if ($p) { $ctl.TxtUpdatePaths.Text = $p } })
    $ctl.BtnBrowseLang.Add_Click({
            $dlg = [System.Windows.Forms.OpenFileDialog]::new()
            $dlg.Title = 'Languages and Optional Features ISO'
            $dlg.Filter = 'ISO files (*.iso)|*.iso|All files (*.*)|*.*'
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $ctl.TxtLangSource.Text = $dlg.FileName }
        })
    $ctl.BtnBrowseAutopilot.Add_Click({
            $dlg = [System.Windows.Forms.OpenFileDialog]::new()
            $dlg.Title = 'Autopilot profile'
            $dlg.Filter = 'Autopilot profile (*.json)|*.json|All files (*.*)|*.*'
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $ctl.TxtAutopilotJson.Text = $dlg.FileName }
        })
    $ctl.BtnClearCustom.Add_Click({
            foreach ($cb in $ctl.EditionPanel.Children) { $cb.IsChecked = $false }
            foreach ($t in 'TxtDriverPaths', 'TxtUpdatePaths', 'TxtLangSource', 'TxtLanguages', 'TxtDefaultLang', 'TxtFeatures', 'TxtAutopilotJson') { $ctl[$t].Text = '' }
            foreach ($k in 'ChkLcu', 'ChkDu', 'ChkHashScript') { $ctl[$k].IsChecked = $false }
            $st.Packs.Clear(); & $refreshPacks
        })
    $ctl.BtnCustomSave.Add_Click({
            $new = New-WimCustomization
            $new.Editions = @($ctl.EditionPanel.Children | Where-Object { $_.IsChecked } | ForEach-Object { [string]$_.Tag })
            $new.DriverPaths = @(Split-WimList $ctl.TxtDriverPaths.Text)
            $new.DriverPacks = @($st.Packs)
            $new.DownloadUpdates = [bool]$ctl.ChkLcu.IsChecked
            $new.DynamicUpdates = [bool]$ctl.ChkDu.IsChecked
            $new.UpdatePaths = @(Split-WimList $ctl.TxtUpdatePaths.Text)
            $new.LanguageSources = @(Split-WimList $ctl.TxtLangSource.Text)
            $new.Languages = @(Split-WimList ($ctl.TxtLanguages.Text -replace '\s+', ','))
            $new.DefaultLanguage = $ctl.TxtDefaultLang.Text.Trim()
            $new.Features = @(Split-WimList $ctl.TxtFeatures.Text)
            $new.AutopilotJson = $ctl.TxtAutopilotJson.Text.Trim().Trim('"')
            $new.AutopilotHashScript = [bool]$ctl.ChkHashScript.IsChecked

            $problems = @()
            foreach ($p in @($new.DriverPaths + $new.UpdatePaths)) { if (-not (Test-Path -LiteralPath $p -PathType Container)) { $problems += "Folder not found: $p" } }
            foreach ($p in $new.LanguageSources) { if (-not (Test-Path -LiteralPath $p)) { $problems += "Not found: $p" } }
            if ($new.Languages.Count -and -not $new.LanguageSources.Count) { $problems += 'Adding languages needs the Languages and Optional Features ISO or folder.' }
            if ($new.DefaultLanguage -and $new.DefaultLanguage -notin $new.Languages -and -not $new.Languages.Count) {
                # Allowed: setting the default to a language already in the image.
            }
            if ($new.AutopilotJson) { try { $null = Test-WimAutopilotJson $new.AutopilotJson } catch { $problems += $_.Exception.Message } }
            if ($problems) {
                [void][System.Windows.MessageBox]::Show(($problems -join "`n`n"), 'Please check', 'OK', 'Warning')
                return
            }
            $script:Custom = $new
            $d.DialogResult = $true
        })

    if ($NoShow) { return $d }
    $null = $d.ShowDialog()
    Sync-UiQueue
    Update-CustomSummary
}

function Start-WimWorker {
    <# Spins up a background runspace carrying the engine plus a small body script.
       Used for both the split pipeline and the ADK install so neither blocks the UI. #>
    param(
        [Parameter(Mandatory)][string]$Body,
        [Parameter(Mandatory)][hashtable]$Variables,
        [Parameter(Mandatory)][string]$Kind
    )
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('sync', $sync)
    $rs.SessionStateProxy.SetVariable('logPath', $script:WimLogPath)
    $rs.SessionStateProxy.SetVariable('appName', $script:AppName)
    $rs.SessionStateProxy.SetVariable('appSlug', $script:AppSlug)
    $rs.SessionStateProxy.SetVariable('appVersion', $script:AppVersion)
    $rs.SessionStateProxy.SetVariable('adkFwLink', $script:AdkFwLink)
    $rs.SessionStateProxy.SetVariable('adkFeatures', $script:AdkFeatures)
    $rs.SessionStateProxy.SetVariable('fat32MaxMB', $script:Fat32MaxMB)
    foreach ($k in $Variables.Keys) { $rs.SessionStateProxy.SetVariable($k, $Variables[$k]) }

    $prelude = @'
$ErrorActionPreference = 'Stop'
$script:WimQueue    = $sync.Queue
$script:WimLogPath  = $logPath
$script:AppName     = $appName
$script:AppSlug     = $appSlug
$script:AppVersion  = $appVersion
$script:AdkFwLink   = $adkFwLink
$script:AdkFeatures = $adkFeatures
$script:Fat32MaxMB  = $fat32MaxMB
'@

    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    $null = $ps.AddScript($Engine.ToString() + "`n" + $prelude + "`n" + $Body)

    $script:CurrentJobKind = $Kind
    $script:PsInstance     = $ps
    $script:RunspaceRef    = $rs
    $sync.Cancel  = $false
    $sync.Running = $true
    $script:Handle = $ps.BeginInvoke()
    $timer.Start()
}

function New-WimLogFile {
    $logDir = [Environment]::ExpandEnvironmentVariables($ui.TxtLog.Text)
    $null = New-Item -ItemType Directory -Path $logDir -Force
    $script:WimLogPath = Join-Path $logDir ("{0}_{1}.log" -f $script:AppSlug, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Set-Content -LiteralPath $script:WimLogPath -Value "# $($script:AppName) $($script:AppVersion) log - $(Get-Date -Format s)" -Encoding UTF8
    $script:WimLogPath
}

# ---- settings load --------------------------------------------------------
$settings = Get-WimSettings
$ui.TxtOutput.Text    = if ($OutputRoot) { $OutputRoot } else { $settings.OutputRoot }
$ui.TxtLog.Text       = if ($LogDirectory) { $LogDirectory } else { $settings.LogDirectory }
$ui.TxtWork.Text      = if ($WorkRoot) { $WorkRoot } else { $settings.WorkRoot }
$ui.TxtSplitSize.Text = if ($PSBoundParameters.ContainsKey('SplitSizeMB')) { $SplitSizeMB } else { $settings.SplitSizeMB }
$ui.TxtSource.Text    = if ($SourcePath) { $SourcePath } else { $settings.LastSource }
$ui.ChkClean.IsChecked = [bool]$settings.CleanWorkFolder
$ui.ChkHash.IsChecked  = [bool]$settings.ComputeHash
$ui.ChkNtfs.IsChecked  = [bool]$settings.CreateNtfsRemainder
$ui.TxtMedia.Text      = ''

$script:DownloadSpec  = $null
$script:SourceImages  = $null
$script:SettingSource = $false
$script:Custom        = ConvertTo-WimCustomization $settings.Customize
if (-not $SourcePath -and $settings.Download -and "$($settings.LastSource)" -like 'Microsoft download:*') {
    $script:DownloadSpec = $settings.Download
    Set-DownloadSourceText
}
elseif ($ui.TxtSource.Text -and (Test-Path -LiteralPath $ui.TxtSource.Text -PathType Leaf)) {
    Set-SourcePath $ui.TxtSource.Text
}
Update-CustomSummary

Update-Badges
Set-StepPlan $script:StepsSplit
Update-UsbList
Add-ConsoleText "$($script:AppName) $($script:AppVersion) ready. Select a source and press Start."
$ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()

# ---- dispatcher pump ------------------------------------------------------
$timer = [Windows.Threading.DispatcherTimer]::new()
$timer.Interval = [TimeSpan]::FromMilliseconds(120)

$timer.Add_Tick({
        try {
            $appended = $false
            $msg = $null
            $drained = 0
            while ($drained -lt 400 -and $sync.Queue.TryDequeue([ref]$msg)) {
                $drained++
                switch ($msg.Kind) {
                    'Log' { Add-ConsoleText $msg.Text; $appended = $true }
                    'Step' { Set-StepVisual -Index $msg.Index -State $msg.State -Detail $msg.Detail }
                    'Progress' {
                        if ($msg.Percent -lt 0) { $ui.Bar.IsIndeterminate = $true }
                        else { $ui.Bar.IsIndeterminate = $false; $ui.Bar.Value = [Math]::Min(100, [Math]::Max(0, $msg.Percent)) }
                        if ($msg.Text) { $ui.TxtStatus.Text = $msg.Text }
                    }
                }
            }
            if ($appended) {
                $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()
                $ui.TxtConsole.ScrollToEnd()
            }

            if ($sync.Running -and $script:Handle -and $script:Handle.IsCompleted) {
                $sync.Running = $false
                $timer.Stop()

                $res = $null
                try { $res = $script:PsInstance.EndInvoke($script:Handle) } catch { }
                try { $script:PsInstance.Dispose(); $script:RunspaceRef.Close(); $script:RunspaceRef.Dispose() } catch { }
                $script:PsInstance = $null

                # Drain anything the worker queued right before finishing.
                while ($sync.Queue.TryDequeue([ref]$msg)) {
                    if ($msg.Kind -eq 'Log') { Add-ConsoleText $msg.Text }
                    elseif ($msg.Kind -eq 'Step') { Set-StepVisual -Index $msg.Index -State $msg.State -Detail $msg.Detail }
                }
                $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()
                $ui.TxtConsole.ScrollToEnd()

                Set-UiBusy $false
                $ui.Bar.IsIndeterminate = $false

                if ($script:CurrentJobKind -eq 'Adk') {
                    $ok = [bool](Get-WimOscdimgPath)
                    $ui.Bar.Value = 0
                    $ui.TxtStatus.Text = if ($ok) { 'Windows ADK Deployment Tools installed - you can start now.' } else { 'The Deployment Tools could not be installed. See the log.' }
                    $ui.TxtStatus.Foreground = if ($ok) { $C.Ok } else { $C.Err }
                    Update-Badges
                    return
                }

                $all = @($res)
                $r = if ($all.Count -gt 0) { $all[-1] } else { $null }
                if ($r -and $r.Success) {
                    $ui.Bar.Value = 100
                    $ui.TxtStatus.Text = 'Completed'
                    $ui.TxtStatus.Foreground = $C.Ok
                    $script:LastOutput = $r.OutputPath
                    $mediaFromRun = if ($r.ContainsKey('MediaRoot')) { $r.MediaRoot } else { '' }
                    if ($mediaFromRun) { $script:LastMediaRoot = $mediaFromRun }

                    $pending = $script:PendingUsb
                    $script:PendingUsb = $null   # cleared unconditionally - never leaks to a later run

                    # Chain into the USB write. The wipe was confirmed before the split started,
                    # so there is no second prompt - but every reason to abort is checked here.
                    if ($script:CurrentJobKind -eq 'Split' -and $pending) {
                        if ($sync.Cancel) {
                            Add-ConsoleText 'Cancel was requested - skipping the USB write. The disk was not touched.'
                            $ui.TxtStatus.Text = 'Split finished; USB write skipped (cancelled).'
                            $ui.TxtStatus.Foreground = $C.Warn
                        }
                        elseif (-not $mediaFromRun) {
                            # e.g. the image was already under the size limit, so nothing was produced.
                            Add-ConsoleText 'The split produced no media to write - skipping the USB write. The disk was not touched.'
                            $ui.TxtStatus.Text = 'Nothing to write to USB.'
                            $ui.TxtStatus.Foreground = $C.Warn
                        }
                        else {
                            try {
                                $chain = $pending.Clone()
                                $chain.MediaPath = $mediaFromRun   # this run's output, never a cached path

                                Add-ConsoleText "Split finished. Writing $($chain.MediaPath) to disk $($chain.DiskNumber)."
                                $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()
                                $ui.TxtConsole.ScrollToEnd()

                                Set-StepPlan $script:StepsUsb
                                $ui.TxtStatus.Text = 'Preparing USB...'
                                $ui.TxtStatus.Foreground = $C.Fg1
                                $ui.Bar.Value = 0
                                Set-UiBusy $true
                                Start-WimWorker -Kind 'Usb' -Variables @{ usbJob = $chain } -Body 'Invoke-WimUsbPrep -Job $usbJob -Sync $sync'
                                return
                            }
                            catch {
                                # Do not leave the window permanently disabled if the handoff fails.
                                $sync.Running = $false
                                Set-UiBusy $false
                                Add-ConsoleText "Could not start the USB write: $($_.Exception.Message)"
                                $ui.TxtStatus.Text = 'Split completed; USB write could not be started.'
                                $ui.TxtStatus.Foreground = $C.Err
                            }
                        }
                    }

                    Update-UsbList
                    [void][System.Windows.MessageBox]::Show($r.Message, "$($script:AppName) - done",
                        'OK', 'Information')
                }
                else {
                    $ui.Bar.Value = 0
                    $msgText = if ($r) { $r.Message } else { 'The worker terminated unexpectedly. See the log.' }
                    $ui.TxtStatus.Text = "Failed: $msgText"
                    $ui.TxtStatus.Foreground = $C.Err
                    for ($i = 0; $i -lt $script:StepRows.Count; $i++) {
                        if ($script:StepRows[$i].Glyph.Text -eq [string][char]0x25D0) { Set-StepVisual -Index $i -State 'Failed' }
                    }
                    # A failed or cancelled split must not fall through into wiping a disk.
                    $script:PendingUsb = $null
                    Update-UsbList
                    [void][System.Windows.MessageBox]::Show($msgText, "$($script:AppName) - failed", 'OK', 'Error')
                }
                Update-Badges
            }
        }
        catch {
            Add-ConsoleText "UI pump error: $($_.Exception.Message)"
        }
    })

# ---- event handlers -------------------------------------------------------
$ui.BtnBrowseSource.Add_Click({
        try {
            $dlg = [System.Windows.Forms.OpenFileDialog]::new()
            $dlg.Title = 'Select a Windows ISO or image file'
            $dlg.Filter = 'Windows media (*.iso;*.wim;*.esd)|*.iso;*.wim;*.esd|ISO files (*.iso)|*.iso|Image files (*.wim;*.esd)|*.wim;*.esd|All files (*.*)|*.*'
            if ($ui.TxtSource.Text -and (Test-Path -LiteralPath $ui.TxtSource.Text)) {
                $dlg.InitialDirectory = Split-Path -Parent $ui.TxtSource.Text
            }
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { Set-SourcePath $dlg.FileName }
        }
        catch { [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Error', 'OK', 'Error') }
    })

# ---- drag and drop a source file anywhere on the window ----------------------
function Get-DroppedSource {
    param($e)
    if (-not $e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { return $null }
    $files = @($e.Data.GetData([Windows.DataFormats]::FileDrop))
    if ($files.Count -ne 1) { return $null }
    if ([System.IO.Path]::GetExtension($files[0]).ToLowerInvariant() -in '.iso', '.wim', '.esd') { return $files[0] }
    return $null
}
$dragOver = {
    param($eventSender, $e)
    $e.Effects = if (-not $sync.Running -and (Get-DroppedSource $e)) { [Windows.DragDropEffects]::Copy } else { [Windows.DragDropEffects]::None }
    $e.Handled = $true
}
$window.Add_PreviewDragOver($dragOver)
$window.Add_PreviewDragEnter($dragOver)
$window.Add_PreviewDrop({
        param($eventSender, $e)
        $e.Handled = $true
        if ($sync.Running) { return }
        $p = Get-DroppedSource $e
        if ($p) { Set-SourcePath $p }
    })

$ui.BtnDownload.Add_Click({ try { Show-DownloadDialog } catch { [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Error', 'OK', 'Error') } })
$ui.BtnCustomize.Add_Click({ try { Show-CustomizeDialog } catch { [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Error', 'OK', 'Error') } })
$ui.TxtSource.Add_TextChanged({
        # Typing over a download choice switches back to a file source.
        if (-not $script:SettingSource -and $script:DownloadSpec -and $ui.TxtSource.Text -notlike 'Microsoft download:*') {
            $script:DownloadSpec = $null
            $ui.TxtSourceInfo.Text = 'The source file is opened read-only and is never modified.'
        }
        if (-not $script:SettingSource) { $script:SourceImages = $null }
    })

$ui.BtnBrowseOutput.Add_Click({ $p = Select-FolderDialog 'Folder for the new ISO' $ui.TxtOutput.Text; if ($p) { $ui.TxtOutput.Text = $p } })
$ui.BtnBrowseLog.Add_Click({ $p = Select-FolderDialog 'Folder for log files' $ui.TxtLog.Text; if ($p) { $ui.TxtLog.Text = $p } })
$ui.BtnBrowseWork.Add_Click({ $p = Select-FolderDialog 'Scratch folder for extracted media' $ui.TxtWork.Text; if ($p) { $ui.TxtWork.Text = $p } })

$ui.BtnCopyLog.Add_Click({
        try { Set-Clipboard -Value $script:ConsoleBuffer.ToString() } catch { }
    })

# ---- USB ------------------------------------------------------------------
$ui.BtnRefreshUsb.Add_Click({ try { Update-UsbList } catch { Add-ConsoleText "Disk enumeration failed: $($_.Exception.Message)" } })
$ui.CmbUsb.Add_SelectionChanged({ try { Update-UsbPlan } catch { } })
$ui.ChkNtfs.Add_Click({ try { Update-UsbPlan } catch { } })

$ui.BtnBrowseMedia.Add_Click({
        try {
            $answer = [System.Windows.MessageBox]::Show(
                "Pick a FOLDER of prepared media?`n`nYes = folder`nNo = ISO file", 'Media source', 'YesNoCancel', 'Question')
            if ($answer -eq 'Cancel') { return }
            if ($answer -eq 'Yes') {
                $p = Select-FolderDialog 'Folder containing the prepared Windows media' $ui.TxtMedia.Text
                if ($p) { $ui.TxtMedia.Text = $p }
            }
            else {
                $dlg = [System.Windows.Forms.OpenFileDialog]::new()
                $dlg.Title = 'Select the ISO to write to the USB'
                $dlg.Filter = 'ISO files (*.iso)|*.iso|All files (*.*)|*.*'
                if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $ui.TxtMedia.Text = $dlg.FileName }
            }
        }
        catch { [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Error', 'OK', 'Error') }
    })

function Confirm-UsbWipe {
    <# Two-stage confirmation. This wipes a whole disk; one careless click is not enough. #>
    param([Parameter(Mandatory)]$Disk)

    $first = [System.Windows.MessageBox]::Show(
        "About to ERASE this disk completely:`n`n  $($Disk.Display)`n`n" +
        "Every partition and all data on it will be destroyed and cannot be recovered.`n`n" +
        "$($ui.TxtUsbPlan.Text)`n`nContinue?",
        'Confirm disk erase', 'YesNo', 'Warning')
    if ($first -ne 'Yes') { return $false }

    $second = [System.Windows.MessageBox]::Show(
        "Final check.`n`nDisk $($Disk.Number) - $($Disk.FriendlyName) - $($Disk.SizeText)$(if ($Disk.Letters) { "`nCurrently mounted as: $($Disk.Letters)" })`n`n" +
        'Is this the correct disk? Choosing Yes starts diskpart immediately.',
        'Last chance', 'YesNo', 'Warning')
    return ($second -eq 'Yes')
}

$ui.BtnPrepUsb.Add_Click({
        try {
            if ($sync.Running) { return }
            if (-not (Test-WimElevated)) {
                [void][System.Windows.MessageBox]::Show('Partitioning a disk requires administrator rights. Restart this script elevated.', 'Not elevated', 'OK', 'Warning')
                return
            }

            $disk = $ui.CmbUsb.SelectedItem
            if (-not $disk) {
                [void][System.Windows.MessageBox]::Show('Select a USB disk first.', 'No target', 'OK', 'Warning')
                return
            }

            $media = $ui.TxtMedia.Text.Trim('"', ' ')
            if (-not $media) { $media = $script:LastMediaRoot }
            if (-not $media -or -not (Test-Path -LiteralPath $media)) {
                [void][System.Windows.MessageBox]::Show(
                    "Select the media to copy - a folder of prepared Windows files, or an ISO.`n`nRun a split first if you have not already; its output folder is used automatically.",
                    'No media', 'OK', 'Warning')
                return
            }

            if (-not (Confirm-UsbWipe -Disk $disk)) { return }

            Save-WimSettings ([ordered]@{
                    WorkRoot            = $ui.TxtWork.Text
                    OutputRoot          = $ui.TxtOutput.Text
                    LogDirectory        = $ui.TxtLog.Text
                    SplitSizeMB         = $ui.TxtSplitSize.Text
                    CleanWorkFolder     = [bool]$ui.ChkClean.IsChecked
                    ComputeHash         = [bool]$ui.ChkHash.IsChecked
                    LastSource          = $ui.TxtSource.Text
                    CreateNtfsRemainder = [bool]$ui.ChkNtfs.IsChecked
                    Customize           = $script:Custom
                    Download            = $script:DownloadSpec
                })

            $null = New-WimLogFile
            $null = $script:ConsoleBuffer.Clear()
            Add-ConsoleText "Log file: $($script:WimLogPath)"
            $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()

            Set-StepPlan $script:StepsUsb
            $ui.TxtStatus.Foreground = $C.Fg1
            $ui.TxtStatus.Text = 'Preparing USB...'
            $ui.Bar.Value = 0
            Set-UiBusy $true

            $usbJob = @{
                DiskNumber          = $disk.Number
                ExpectName          = $disk.FriendlyName
                ExpectSerial        = $disk.SerialNumber
                ExpectSize          = [long]$disk.SizeBytes
                MediaPath           = $media
                CreateNtfsRemainder = [bool]$ui.ChkNtfs.IsChecked
                BootLabel           = 'WINSETUP'
                DataLabel           = 'DATA'
            }

            Start-WimWorker -Kind 'Usb' -Variables @{ usbJob = $usbJob } -Body 'Invoke-WimUsbPrep -Job $usbJob -Sync $sync'
        }
        catch {
            $sync.Running = $false
            Set-UiBusy $false
            [void][System.Windows.MessageBox]::Show("Could not start: $($_.Exception.Message)", 'Error', 'OK', 'Error')
        }
    })

$ui.BtnOpenLog.Add_Click({
        if ($script:WimLogPath -and (Test-Path -LiteralPath $script:WimLogPath)) { Start-Process notepad.exe $script:WimLogPath }
        elseif (Test-Path -LiteralPath $ui.TxtLog.Text) { Start-Process explorer.exe $ui.TxtLog.Text }
    })

$ui.BtnOpenOut.Add_Click({
        $target = if ($script:LastOutput -and (Test-Path -LiteralPath $script:LastOutput)) {
            if ((Get-Item -LiteralPath $script:LastOutput).PSIsContainer) { $script:LastOutput }
            else { "/select,`"$script:LastOutput`"" }
        }
        elseif (Test-Path -LiteralPath $ui.TxtOutput.Text) { $ui.TxtOutput.Text }
        else { $null }
        if ($target) { Start-Process explorer.exe $target }
    })

$ui.BtnCancel.Add_Click({
        $sync.Cancel = $true
        $ui.BtnCancel.IsEnabled = $false
        $ui.TxtStatus.Text = 'Cancelling - waiting for the current tool to stop...'
        $ui.TxtStatus.Foreground = $C.Warn
    })

function Start-AdkInstall {
    <# Installs only the ADK Deployment Tools (oscdimg.exe). Returns $true if the install started. #>
    if ($sync.Running) { return $false }
    if (-not (Test-WimElevated)) {
        [void][System.Windows.MessageBox]::Show('Installing the Windows ADK Deployment Tools requires administrator rights. Restart WinMedia Builder as administrator.', 'Not elevated', 'OK', 'Warning')
        return $false
    }
    $answer = [System.Windows.MessageBox]::Show(
        "Install the Windows ADK Deployment Tools now?`n`n" +
        "Only the Deployment Tools feature is installed (it contains oscdimg.exe). The rest of the ADK and the WinPE add-on are not needed and are skipped.`n`n" +
        "winget is used when available, otherwise the Microsoft installer is downloaded and its signature checked. This takes a few minutes.",
        'Install Windows ADK Deployment Tools', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return $false }

    try {
        $null = New-WimLogFile
        $null = $script:ConsoleBuffer.Clear()
        Add-ConsoleText "Log file: $($script:WimLogPath)"
        $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()

        Set-UiBusy $true
        $ui.Bar.IsIndeterminate = $true
        $ui.TxtStatus.Text = 'Installing Windows ADK Deployment Tools...'
        $ui.TxtStatus.Foreground = $C.Fg1

        Start-WimWorker -Kind 'Adk' -Variables @{} -Body 'Install-WimAdk -Sync $sync | Out-Null'
        return $true
    }
    catch {
        $sync.Running = $false
        Set-UiBusy $false
        $ui.Bar.IsIndeterminate = $false
        [void][System.Windows.MessageBox]::Show($_.Exception.Message, 'Error', 'OK', 'Error')
        return $false
    }
}

$ui.BtnAdk.Add_Click({ $null = Start-AdkInstall })

$ui.BtnStart.Add_Click({
        try {
            if ($sync.Running) { return }

            $src = $ui.TxtSource.Text.Trim('"', ' ')
            $dl = $script:DownloadSpec
            if (-not $dl -and (-not $src -or -not (Test-Path -LiteralPath $src -PathType Leaf))) {
                [void][System.Windows.MessageBox]::Show('Select a valid ISO, WIM or ESD file first, or click Download.', 'No source', 'OK', 'Warning')
                return
            }
            $isMediaSource = $dl -or [System.IO.Path]::GetExtension($src).ToLowerInvariant() -eq '.iso'
            # An ISO source ends with an oscdimg rebuild - check for it now, not after a long extract.
            if ($isMediaSource -and -not (Get-WimOscdimgPath)) {
                $null = Start-AdkInstall
                return
            }

            $sizeMB = 0
            if (-not [int]::TryParse($ui.TxtSplitSize.Text, [ref]$sizeMB) -or $sizeMB -lt 100 -or $sizeMB -gt 32000) {
                [void][System.Windows.MessageBox]::Show('Max part size must be a number between 100 and 32000 MB. 4000 is the safe FAT32 value.', 'Invalid size', 'OK', 'Warning')
                return
            }

            # Friendly reminder: building the ISO and writing the USB stick in one go is quicker
            # than writing it afterwards (that has to copy everything out of the new ISO again).
            # Only for ISO sources - a bare WIM/ESD only produces .swm parts, not bootable media.
            if (-not $ui.ChkUsbAfterSplit.IsChecked -and $isMediaSource) {
                if (-not $ui.CmbUsb.SelectedItem) {
                    $ask = [System.Windows.MessageBox]::Show(
                        "Do you also want a bootable USB stick?`n`n" +
                        "It is quickest to write it in the same run, straight after the ISO is built.`n`n" +
                        "Yes = I'll plug in a USB stick now (plug it in first, then click Yes)`n" +
                        "No = only build the ISO`n" +
                        'Cancel = go back',
                        'Write to a USB stick too?', 'YesNoCancel', 'Question')
                    if ($ask -eq 'Cancel') { return }
                    if ($ask -eq 'Yes') {
                        Update-UsbList
                        if (-not $ui.CmbUsb.SelectedItem) {
                            [void][System.Windows.MessageBox]::Show(
                                "No USB stick was found. Plug it in, wait a few seconds and click Start again.",
                                'No USB stick found', 'OK', 'Warning')
                            return
                        }
                        $ui.ChkUsbAfterSplit.IsChecked = $true
                    }
                }
                else {
                    $ask = [System.Windows.MessageBox]::Show(
                        "A USB stick is plugged in:`n`n  $($ui.CmbUsb.SelectedItem.Display)`n`n" +
                        "Do you want to write the new ISO to it when it is done? It is quickest in the same run.`n`n" +
                        "Yes = build the ISO and write the USB stick (the stick is erased; you confirm on the next screen)`n" +
                        "No = only build the ISO`n" +
                        'Cancel = go back',
                        'Write to the USB stick too?', 'YesNoCancel', 'Question')
                    if ($ask -eq 'Cancel') { return }
                    if ($ask -eq 'Yes') { $ui.ChkUsbAfterSplit.IsChecked = $true }
                }
            }

            # If the run is going to end by wiping a disk, confirm that now rather than
            # springing a destructive prompt on the user 20 minutes later.
            $script:PendingUsb = $null
            if ($ui.ChkUsbAfterSplit.IsChecked) {
                if (-not (Test-WimElevated)) {
                    [void][System.Windows.MessageBox]::Show('Writing to USB requires administrator rights. Restart elevated or clear the USB option.', 'Not elevated', 'OK', 'Warning')
                    return
                }
                $disk = $ui.CmbUsb.SelectedItem
                if (-not $disk) {
                    [void][System.Windows.MessageBox]::Show('Select a USB disk, or clear "Also write to USB after a split".', 'No USB target', 'OK', 'Warning')
                    return
                }
                if (-not (Confirm-UsbWipe -Disk $disk)) { return }
                # Identity is captured at confirm time and re-verified before the wipe - the
                # split can take 30+ minutes, and disk numbers get recycled when sticks are swapped.
                $script:PendingUsb = @{
                    DiskNumber          = $disk.Number
                    ExpectName          = $disk.FriendlyName
                    ExpectSerial        = $disk.SerialNumber
                    ExpectSize          = [long]$disk.SizeBytes
                    MediaPath           = ''       # filled in from the split result
                    CreateNtfsRemainder = [bool]$ui.ChkNtfs.IsChecked
                    BootLabel           = 'WINSETUP'
                    DataLabel           = 'DATA'
                }
            }

            # Persist choices for next launch.
            Save-WimSettings ([ordered]@{
                    WorkRoot            = $ui.TxtWork.Text
                    OutputRoot          = $ui.TxtOutput.Text
                    LogDirectory        = $ui.TxtLog.Text
                    SplitSizeMB         = $sizeMB
                    CleanWorkFolder     = [bool]$ui.ChkClean.IsChecked
                    ComputeHash         = [bool]$ui.ChkHash.IsChecked
                    LastSource          = $src
                    CreateNtfsRemainder = [bool]$ui.ChkNtfs.IsChecked
                    Customize           = $script:Custom
                    Download            = $script:DownloadSpec
                })

            $null = New-WimLogFile
            $null = $script:ConsoleBuffer.Clear()
            Add-ConsoleText "Log file: $($script:WimLogPath)"
            $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()

            $plan = @($script:StepsSplit)
            if ($script:PendingUsb) { $plan += 'Write to USB' }
            Set-StepPlan $plan

            $ui.TxtStatus.Foreground = $C.Fg1
            $ui.TxtStatus.Text = 'Starting...'
            $ui.Bar.Value = 0
            Set-UiBusy $true

            $job = @{
                SourcePath      = $src
                WorkRoot        = $ui.TxtWork.Text
                OutputRoot      = $ui.TxtOutput.Text
                SplitSizeMB     = $sizeMB
                CleanWorkFolder = [bool]$ui.ChkClean.IsChecked
                ComputeHash     = [bool]$ui.ChkHash.IsChecked
                KeepMediaForUsb = [bool]$script:PendingUsb
                CacheRoot       = Join-Path $ui.TxtWork.Text 'Cache'
                Download        = $dl
            }
            foreach ($k in $script:Custom.Keys) { $job[$k] = $script:Custom[$k] }

            Start-WimWorker -Kind 'Split' -Variables @{ job = $job } -Body 'Invoke-WimSplitJob -Job $job -Sync $sync'
        }
        catch {
            $sync.Running = $false
            Set-UiBusy $false
            [void][System.Windows.MessageBox]::Show("Could not start: $($_.Exception.Message)", 'Error', 'OK', 'Error')
        }
    })

$window.Add_Closing({
        param($eventSender, $e)
        if ($sync.Running) {
            $a = [System.Windows.MessageBox]::Show('A run is in progress. Cancel it and close?', 'Still running', 'YesNo', 'Warning')
            if ($a -ne 'Yes') { $e.Cancel = $true; return }
            $sync.Cancel = $true
        }
        try { $timer.Stop() } catch { }
        try { if ($script:PsInstance) { $script:PsInstance.Stop(); $script:PsInstance.Dispose() } } catch { }
        try { if ($script:RunspaceRef) { $script:RunspaceRef.Close(); $script:RunspaceRef.Dispose() } } catch { }
    })

# Warn once, up front, rather than failing three minutes into a run.
if (-not (Test-WimElevated)) {
    Add-ConsoleText 'WARNING: not running elevated. Mounting an ISO requires administrator rights.'
    $ui.TxtConsole.Text = $script:ConsoleBuffer.ToString()
}

# Test aid: render the window (and the dialogs) to PNG files without showing anything, then exit.
if ($ScreenshotPath) {
    function Save-WimVisual {
        param($Root, [int]$Width, [int]$Height, [string]$Path)
        $Root.Background = [Windows.Media.SolidColorBrush]::new([Windows.Media.Color]::FromRgb(0x20, 0x20, 0x20))
        $Root.Measure([Windows.Size]::new($Width, $Height))
        $Root.Arrange([Windows.Rect]::new(0, 0, $Width, $Height))
        $Root.UpdateLayout()
        $bmp = [Windows.Media.Imaging.RenderTargetBitmap]::new($Width, $Height, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
        $bmp.Render($Root)
        $enc = [Windows.Media.Imaging.PngBitmapEncoder]::new()
        $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
        $fs = [IO.File]::Create($Path)
        try { $enc.Save($fs) } finally { $fs.Dispose() }
        Write-Host "Saved $Path"
    }
    $base = [IO.Path]::ChangeExtension($ScreenshotPath, $null).TrimEnd('.')
    Save-WimVisual $window.Content 1280 900 $ScreenshotPath
    # Fill the dialogs with sample choices so their set-up code runs too.
    $script:Custom = New-WimCustomization
    $script:Custom.Editions = @('Enterprise', 'Professional')
    $script:Custom.DriverPacks = @([pscustomobject]@{ Vendor = 'HP'; Model = 'HP EliteBook 840 14 inch G10 Notebook PC'; Os = 'Windows 11 64-bit, 24H2'; Date = '2025-11-27'; Size = 2GB; Url = 'https://example.invalid/sp.exe'; Hash = ''; HashType = 'SHA256'; Id = 'sp1' })
    $script:Custom.DownloadUpdates = $true
    $script:Custom.Languages = @('da-dk'); $script:Custom.DefaultLanguage = 'da-DK'; $script:Custom.LanguageSources = @('D:\ISO\LOF.iso')
    $script:Custom.Features = @('NetFx3'); $script:Custom.AutopilotHashScript = $true
    Update-CustomSummary
    Save-WimVisual $window.Content 1280 900 "$base-custom-main.png"
    $dlg = Show-CustomizeDialog -NoShow
    Save-WimVisual $dlg.Content 840 1500 "$base-customize.png"
    $dlg = Show-DownloadDialog -NoShow
    if ($dlg) { Save-WimVisual $dlg.Content 600 460 "$base-download.png" }
    exit 0
}

$null = $window.ShowDialog()

#endregion
