<#
.SYNOPSIS
    Windows, Browser & Application Cache Cleaner (Manual Mode)
.DESCRIPTION
    Script don dep file tam, cache trinh duyet, cache ung dung, log, GPU shader cache va dev cache tren Windows.
    Yeu cau quyen Administrator de xu ly cac file he thong (C:\Windows\Temp, DeliveryOptimization, DISM...).
#>
param (
    [switch]$Relaunched,
    [switch]$SkipUpdateCheck
)

$ScriptVersion = "1.0.0"
$GitHubRepo = "Hieu-NM17/WindowsTrashRemover"
$ScriptRepoRelativePath = "Manual/Clean-WindowsCache.ps1"

# 1. Kiem tra va tu dong yeu cau quyen Administrator & Windows Terminal (co co chong lap vo han)
$currentUser = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = New-Object Security.Principal.WindowsPrincipal($currentUser)
$isAdmin = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

$hasWT = [bool](Get-Command wt.exe -ErrorAction SilentlyContinue)
$inWT = [bool]$env:WT_SESSION
$canUseWT = $hasWT -and ($PSCommandPath -notmatch ';')
$skipUpdateFlag = if ($SkipUpdateCheck) { " -SkipUpdateCheck" } else { "" }

if (-not $isAdmin) {
    Write-Warning "Dang khoi chay lai de cap quyen Administrator..."
    $psArgs = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Relaunched$skipUpdateFlag"
    try {
        if ($canUseWT -and -not $inWT -and -not $Relaunched) {
            $wtArgs = "powershell.exe $psArgs"
            Start-Process wt.exe -ArgumentList $wtArgs -Verb RunAs -ErrorAction Stop
        } else {
            Start-Process powershell.exe -ArgumentList $psArgs -Verb RunAs -ErrorAction Stop
        }
        exit
    } catch {
        try {
            Start-Process powershell.exe -ArgumentList $psArgs -Verb RunAs -ErrorAction Stop
            exit
        } catch {
            Write-Error "Khong the cap quyen Administrator. Vui long chuot phai chon Run as administrator."
            Start-Sleep -Seconds 3
            exit 1
        }
    }
} elseif ($canUseWT -and -not $inWT -and -not $Relaunched) {
    try {
        $wtArgs = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Relaunched$skipUpdateFlag"
        Start-Process wt.exe -ArgumentList $wtArgs -ErrorAction Stop
        exit
    } catch {
        # Tiep tuc chay trong cua so hien tai neu Windows Terminal loi
    }
}

# Doi mau nen thanh den, chu thanh xanh la
$Host.UI.RawUI.BackgroundColor = "Black"
$Host.UI.RawUI.ForegroundColor = "Green"

# Doi font chu thanh Consolas (Chi tac dung voi conhost)
try {
    $fontCode = @"
    using System;
    using System.Runtime.InteropServices;
    public static class ConsoleFont {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct CONSOLE_FONT_INFO_EX {
            public uint cbSize;
            public uint nFont;
            public short dwFontSizeX;
            public short dwFontSizeY;
            public int FontFamily;
            public int FontWeight;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
            public string FaceName;
        }
        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern IntPtr GetStdHandle(int nStdHandle);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool SetCurrentConsoleFontEx(IntPtr hConsoleOutput, bool bMaximumWindow, ref CONSOLE_FONT_INFO_EX lpConsoleCurrentFontEx);

        public static void SetFont(string fontName, short fontSize) {
            IntPtr hnd = GetStdHandle(-11);
            CONSOLE_FONT_INFO_EX info = new CONSOLE_FONT_INFO_EX();
            info.cbSize = (uint)Marshal.SizeOf(info);
            info.FaceName = fontName;
            info.dwFontSizeX = 0;
            info.dwFontSizeY = fontSize;
            info.FontWeight = 400;
            SetCurrentConsoleFontEx(hnd, false, ref info);
        }
    }
"@
    if (-not ([System.Management.Automation.PSTypeName]'ConsoleFont').Type) {
        Add-Type -TypeDefinition $fontCode -Language CSharp
    }
    [ConsoleFont]::SetFont("Consolas", 16)
} catch {
    # Bo qua neu moi truong khong ho tro
}

# =============================================================================
# CAC HAM HO TRO AN TOAN DUNG CHUNG
# =============================================================================

function Test-SafePath {
    param (
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,
        [ValidateSet("Any", "Container", "Leaf")]
        [string]$PathType = "Any"
    )

    if ([string]::IsNullOrWhiteSpace($LiteralPath)) {
        return $false
    }

    try {
        if ($PathType -eq "Any") {
            return [bool](Test-Path -LiteralPath $LiteralPath -ErrorAction Stop)
        }
        return [bool](Test-Path -LiteralPath $LiteralPath -PathType $PathType -ErrorAction Stop)
    } catch {
        return $false
    }
}

function Format-ByteSize {
    param ([long]$Bytes)

    if ($Bytes -ge 1GB) {
        return ("{0:N2} GB" -f ($Bytes / 1GB))
    } elseif ($Bytes -ge 1MB) {
        return ("{0:N2} MB" -f ($Bytes / 1MB))
    } elseif ($Bytes -ge 1KB) {
        return ("{0:N2} KB" -f ($Bytes / 1KB))
    }
    return "$Bytes Bytes"
}

# Duyet cay thu muc an toan trong PowerShell 5.1:
# - TUYET DOI KHONG di xuyen qua Junction / Symlink (ReparsePoint)
# - Bao ve thu muc tai lieu tam Office (Content.Word/MSO/Outlook) va file cau truc he thong (desktop.ini/container.dat)
# - Ho tro loc do tuoi file toi thieu (MinAgeMinutes) cho %TEMP% va C:\Windows\Temp
function Get-SafeTreeItems {
    param (
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,
        [int]$MinAgeMinutes = 0,
        [switch]$IncludeProtectedItems
    )

    $Files = New-Object 'System.Collections.Generic.List[System.IO.FileInfo]'
    $Dirs = New-Object 'System.Collections.Generic.List[System.IO.DirectoryInfo]'

    $ProtectedSubDirs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($PDir in @("Content.Word", "Content.MSO", "Content.Outlook")) {
        [void]$ProtectedSubDirs.Add($PDir)
    }

    $ProtectedFiles = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($PFile in @("desktop.ini", "container.dat", "counters.dat")) {
        [void]$ProtectedFiles.Add($PFile)
    }

    $UseAgeFilter = ($MinAgeMinutes -gt 0)
    $AgeCutoff = if ($UseAgeFilter) { (Get-Date).AddMinutes(-$MinAgeMinutes) } else { [datetime]::MaxValue }

    $RootItem = $null
    try {
        $RootItem = Get-Item -LiteralPath $LiteralPath -Force -ErrorAction Stop
    } catch {
        return [PSCustomObject]@{ Exists = $false; IsFile = $false; Root = $null; Files = @(); Dirs = @() }
    }

    if (-not $RootItem) {
        return [PSCustomObject]@{ Exists = $false; IsFile = $false; Root = $null; Files = @(); Dirs = @() }
    }

    # Neu ban than RootItem la ReparsePoint (Junction/Symlink) thi bo qua de tranh xoa nham dich
    if (($RootItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
        return [PSCustomObject]@{ Exists = $true; IsFile = $false; Root = $RootItem; Files = @(); Dirs = @() }
    }

    if (-not $RootItem.PSIsContainer) {
        if ($IncludeProtectedItems -or -not $ProtectedFiles.Contains($RootItem.Name)) {
            if (-not $UseAgeFilter -or $RootItem.LastWriteTime -lt $AgeCutoff) {
                $Files.Add([System.IO.FileInfo]$RootItem)
            }
        }
        return [PSCustomObject]@{ Exists = $true; IsFile = $true; Root = $RootItem; Files = @($Files); Dirs = @() }
    }

    $Stack = New-Object 'System.Collections.Generic.Stack[string]'
    $Stack.Push($RootItem.FullName)

    while ($Stack.Count -gt 0) {
        $CurrentDir = $Stack.Pop()
        $Children = $null
        try {
            $Children = Get-ChildItem -LiteralPath $CurrentDir -Force -ErrorAction SilentlyContinue
        } catch {
            continue
        }

        foreach ($Child in $Children) {
            if (($Child.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                continue
            }

            if ($Child.PSIsContainer) {
                if (-not $IncludeProtectedItems -and $ProtectedSubDirs.Contains($Child.Name)) {
                    continue
                }
                if (-not $UseAgeFilter -or $Child.LastWriteTime -lt $AgeCutoff) {
                    $Dirs.Add([System.IO.DirectoryInfo]$Child)
                }
                $Stack.Push($Child.FullName)
            } else {
                if (-not $IncludeProtectedItems -and $ProtectedFiles.Contains($Child.Name)) {
                    continue
                }
                if (-not $UseAgeFilter -or $Child.LastWriteTime -lt $AgeCutoff) {
                    $Files.Add([System.IO.FileInfo]$Child)
                }
            }
        }
    }

    return [PSCustomObject]@{
        Exists = $true
        IsFile = $false
        Root   = $RootItem
        Files  = @($Files)
        Dirs   = @($Dirs)
    }
}

function Get-CleanableFiles {
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [int]$MinAgeMinutes = 0,
        [switch]$IncludeProtectedItems
    )

    $Tree = Get-SafeTreeItems -LiteralPath $Path -MinAgeMinutes $MinAgeMinutes -IncludeProtectedItems:$IncludeProtectedItems
    return $Tree.Files
}

# Quet 1 luot AppData (Roaming, Local, LocalLow) voi danh sach loai tru chat che
# de bao ve ma nguon ung dung, extension, token dang nhap Windows/Microsoft va du lieu OneNote.
function Get-AppDataCategorizedFolders {
    param (
        [string[]]$AppDataRoots = @(
            $env:APPDATA,
            $env:LOCALAPPDATA,
            (Join-Path -Path $env:USERPROFILE -ChildPath "AppData\LocalLow")
        )
    )

    $CacheNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($N in @(
        "Cache",
        "Code Cache",
        "CacheStorage",
        "GrShaderCache",
        "GPUCache",
        "DawnGraphiteCache",
        "DawnWebGPUCache",
        "ShaderCache",
        "CachedData",
        "CachedExtensionVSIXs",
        "INetCache"
    )) { [void]$CacheNames.Add($N) }

    $CrashpadNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    [void]$CrashpadNames.Add("Crashpad")

    $LogNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    [void]$LogNames.Add("Logs")

    # Cac thu muc TUYET DOI KHONG buoc vao de tranh xoa code/package, extension, OneNote notebook hay token WAM
    $ExcludedDirNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($Ex in @(
        # Ma nguon, bo cai ung dung, package manager & moi truong dev
        "Programs",
        "node_modules",
        "site-packages",
        "dist-packages",
        "vendor",
        "__pycache__",
        "Extensions",
        "pnpm",
        "npm",
        "npm-cache",
        "pip",
        "NuGet",
        "uv",
        "Yarn",
        "Cargo",
        "Composer",
        "go-build",
        "conda",
        "conda-anaconda-tos",
        "Docker",
        "wsl",
        "VirtualStore",
        # Du lieu nguoi dung, IDE storage/history, web storage, backup, dong bo va xac thuc he thong nhay cam
        "OneNote",
        "OfficeFileCache",
        "Content.Word",
        "Content.MSO",
        "Content.Outlook",
        "TokenBroker",
        "Identity",
        "IdentityCache",
        "Credentials",
        "Protect",
        "Vault",
        "Crypto",
        "SystemCertificates",
        "ConnectedDevicesPlatform",
        "CloudStore",
        "Sync Data",
        "Workspaces",
        "globalStorage",
        "workspaceStorage",
        "History",
        "Local Storage",
        "Session Storage",
        "IndexedDB",
        "MobileSync",
        "gnupg",
        "Exodus",
        "Electrum",
        "Ethereum",
        "Bitcoin"
    )) { [void]$ExcludedDirNames.Add($Ex) }

    $CachePaths = New-Object 'System.Collections.Generic.List[string]'
    $CrashpadPaths = New-Object 'System.Collections.Generic.List[string]'
    $LogPaths = New-Object 'System.Collections.Generic.List[string]'

    $UniqueRoots = @($AppDataRoots | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
    $ExcludedRoots = @()

    foreach ($ExcludedPath in @($env:TEMP, $env:TMP)) {
        if (-not [string]::IsNullOrWhiteSpace($ExcludedPath)) {
            try {
                $ExcludedRoots += [System.IO.Path]::GetFullPath($ExcludedPath).TrimEnd('\', '/')
            } catch {}
        }
    }
    $ExcludedRoots = @($ExcludedRoots | Sort-Object -Unique)

    foreach ($Root in $UniqueRoots) {
        if (-not (Test-SafePath -LiteralPath $Root -PathType Container)) {
            continue
        }

        $RootItem = Get-Item -LiteralPath $Root -Force -ErrorAction SilentlyContinue
        if (-not $RootItem -or (($RootItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0)) {
            continue
        }

        $PendingDirectories = New-Object 'System.Collections.Generic.Stack[string]'
        $PendingDirectories.Push($RootItem.FullName)

        while ($PendingDirectories.Count -gt 0) {
            $CurrentPath = $PendingDirectories.Pop()
            $ChildDirectories = Get-ChildItem -LiteralPath $CurrentPath -Directory -Force -ErrorAction SilentlyContinue

            foreach ($Directory in $ChildDirectories) {
                if (($Directory.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                    continue
                }

                $DirName = $Directory.Name

                # Loai tru theo ten thu muc nhay cam va cac thu muc bo cai Squirrel/Electron/WSL
                if ($ExcludedDirNames.Contains($DirName) -or
                    $DirName -like "app-*" -or
                    $DirName -like "phoenix-*" -or
                    $DirName -like "*-updater" -or
                    $DirName -like "CanonicalGroupLimited*") {
                    continue
                }

                $DirectoryFullPath = $Directory.FullName.TrimEnd('\', '/')
                $IsExcludedPath = $false
                foreach ($ExcludedRoot in $ExcludedRoots) {
                    $ExcludedPrefix = $ExcludedRoot + [System.IO.Path]::DirectorySeparatorChar
                    if ($DirectoryFullPath.Equals($ExcludedRoot, [System.StringComparison]::OrdinalIgnoreCase) -or
                        $DirectoryFullPath.StartsWith($ExcludedPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $IsExcludedPath = $true
                        break
                    }
                }
                if ($IsExcludedPath) {
                    continue
                }

                if ($CacheNames.Contains($DirName)) {
                    $CachePaths.Add($Directory.FullName)
                    continue
                }

                if ($CrashpadNames.Contains($DirName)) {
                    $CrashpadPaths.Add($Directory.FullName)
                    continue
                }

                if ($LogNames.Contains($DirName)) {
                    $LogPaths.Add($Directory.FullName)
                    continue
                }

                $PendingDirectories.Push($Directory.FullName)
            }
        }
    }

    return [PSCustomObject]@{
        Cache    = @($CachePaths | Sort-Object -Unique)
        Crashpad = @($CrashpadPaths | Sort-Object -Unique)
        Logs     = @($LogPaths | Sort-Object -Unique)
    }
}

# Chi lay thu muc con pending\ cua cac app Electron *-updater (khong xoa thu muc goc hay blockmap)
function Get-ElectronPendingUpdaterFolders {
    $Results = @()
    if (-not (Test-SafePath -LiteralPath $env:LOCALAPPDATA -PathType Container)) {
        return @()
    }

    $UpdaterDirs = Get-ChildItem -LiteralPath $env:LOCALAPPDATA -Directory -Filter "*-updater" -Force -ErrorAction SilentlyContinue
    foreach ($Dir in $UpdaterDirs) {
        if (($Dir.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
        $PendingDir = Join-Path -Path $Dir.FullName -ChildPath "pending"
        if (Test-SafePath -LiteralPath $PendingDir -PathType Container) {
            $AppName = $Dir.Name -replace '-updater$', ''
            $Results += [PSCustomObject]@{
                AppName     = $AppName
                PendingPath = $PendingDir
            }
        }
    }
    return $Results
}

function Test-ElectronUpdaterBusy {
    param (
        [Parameter(Mandatory = $true)]
        $UpdaterItem
    )

    $Candidates = @($UpdaterItem.AppName, ($UpdaterItem.AppName -replace '-', '')) | Select-Object -Unique
    foreach ($ProcName in $Candidates) {
        if (-not [string]::IsNullOrWhiteSpace($ProcName)) {
            if (Get-Process -Name $ProcName -ErrorAction SilentlyContinue) {
                return "Ung dung '$ProcName' dang chay"
            }
        }
    }

    # Tranh xoa ban cap nhat vua moi tai trong 30 phut gan nhat (co the sap cai khi app khoi dong lai)
    $RecentCutoff = (Get-Date).AddMinutes(-30)
    $RecentFiles = Get-ChildItem -LiteralPath $UpdaterItem.PendingPath -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -gt $RecentCutoff }
    if ($RecentFiles) {
        return "Co file cap nhat vua tai trong 30 phut gan nhat"
    }

    return $null
}

# Chi lay cac goi .nupkg cu hon va SquirrelTemp trong Discord\packages (giu RELEASES va .nupkg dang dung)
function Get-DiscordOldPackageTargets {
    $PackagesDir = Join-Path -Path $env:LOCALAPPDATA -ChildPath "Discord\packages"
    $Targets = New-Object 'System.Collections.Generic.List[string]'

    if (-not (Test-SafePath -LiteralPath $PackagesDir -PathType Container)) {
        return @()
    }

    $KeepNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $ReleasesFile = Join-Path -Path $PackagesDir -ChildPath "RELEASES"
    $ParsedReleases = $false

    if (Test-SafePath -LiteralPath $ReleasesFile -PathType Leaf) {
        try {
            $Lines = Get-Content -LiteralPath $ReleasesFile -ErrorAction Stop
            foreach ($Line in $Lines) {
                $Trimmed = $Line.Trim()
                if ([string]::IsNullOrWhiteSpace($Trimmed)) { continue }
                $Parts = $Trimmed -split '\s+'
                if ($Parts.Count -ge 2 -and $Parts[1] -like '*.nupkg') {
                    [void]$KeepNames.Add($Parts[1])
                    $ParsedReleases = $true
                }
            }
        } catch {
            $ParsedReleases = $false
        }
    }

    $NupkgFiles = @(Get-ChildItem -LiteralPath $PackagesDir -File -Filter "*.nupkg" -Force -ErrorAction SilentlyContinue |
        Sort-Object -Property LastWriteTime -Descending)

    if (-not $ParsedReleases -and $NupkgFiles.Count -gt 0) {
        [void]$KeepNames.Add($NupkgFiles[0].Name)
    }

    foreach ($Pkg in $NupkgFiles) {
        if (-not $KeepNames.Contains($Pkg.Name)) {
            $Targets.Add($Pkg.FullName)
        }
    }

    $SquirrelTemp = Join-Path -Path $PackagesDir -ChildPath "SquirrelTemp"
    if (Test-SafePath -LiteralPath $SquirrelTemp -PathType Container) {
        $Targets.Add($SquirrelTemp)
    }

    return @($Targets)
}

# Thu thap danh sach SID dang hoat dong / hop le tren ban Windows hien tai (fail-safe)
function Get-ActiveSystemSids {
    $KnownSids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $CurrentSid = ""
    $LookupOk = $false

    try {
        $CurrentSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        if (-not [string]::IsNullOrWhiteSpace($CurrentSid)) {
            [void]$KnownSids.Add($CurrentSid)
        }
    } catch {}

    foreach ($WellKnown in @("S-1-5-18", "S-1-5-19", "S-1-5-20")) {
        [void]$KnownSids.Add($WellKnown)
    }

    try {
        $ProfileKeys = Get-ChildItem -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' -ErrorAction Stop
        foreach ($Key in $ProfileKeys) {
            if (-not [string]::IsNullOrWhiteSpace($Key.PSChildName)) {
                [void]$KnownSids.Add($Key.PSChildName)
                $LookupOk = $true
            }
        }
    } catch {}

    try {
        $Profiles = Get-CimInstance Win32_UserProfile -ErrorAction SilentlyContinue
        foreach ($Prof in $Profiles) {
            if (-not [string]::IsNullOrWhiteSpace($Prof.SID)) {
                [void]$KnownSids.Add($Prof.SID)
                $LookupOk = $true
            }
        }
    } catch {}

    try {
        $LocalAccounts = Get-CimInstance Win32_UserAccount -Filter "LocalAccount=True" -ErrorAction SilentlyContinue
        foreach ($Acc in $LocalAccounts) {
            if (-not [string]::IsNullOrWhiteSpace($Acc.SID)) {
                [void]$KnownSids.Add($Acc.SID)
                $LookupOk = $true
            }
        }
    } catch {}

    if ([string]::IsNullOrWhiteSpace($CurrentSid)) {
        $LookupOk = $false
    }

    return [PSCustomObject]@{
        CurrentSid = $CurrentSid
        Sids       = $KnownSids
        LookupOk   = $LookupOk
    }
}

function Test-IsOrphanedRecycleSid {
    param (
        [Parameter(Mandatory = $true)]
        [string]$SidString,
        [Parameter(Mandatory = $true)]
        $ActiveSidInfo
    )

    if (-not $ActiveSidInfo -or -not $ActiveSidInfo.LookupOk) {
        return $false
    }

    # Chi xet SID tai khoan nguoi dung Windows / Entra ID (tuyet doi khong dong vao S-1-5-18/19/20/80 hay thu muc la)
    if ($SidString -notmatch '^S-1-(5-21|12-1)-\d+-\d+-\d+-\d+$') {
        return $false
    }

    if ($ActiveSidInfo.Sids.Contains($SidString)) {
        return $false
    }

    # Kiem tra bo sung bang SecurityIdentifier.Translate de bao ve tai khoan hop le chua tao profile
    try {
        $SidObj = New-Object System.Security.Principal.SecurityIdentifier($SidString)
        $Account = $SidObj.Translate([System.Security.Principal.NTAccount])
        if ($Account -and -not [string]::IsNullOrWhiteSpace($Account.Value)) {
            return $false
        }
    } catch {
        $Ex = $_.Exception
        while ($Ex) {
            if ($Ex -is [System.Security.Principal.IdentityNotMappedException]) {
                return $true
            }
            $Ex = $Ex.InnerException
        }
        # Loi he thong khac (vd: mat ket noi Domain Controller) -> bao ve an toan, khong coi la mo coi
        return $false
    }

    return $false
}

# Tach rieng Recycle Bin cua user hien tai, SID mo coi (Windows cu), va SID SYSTEM / user hop le khac
function Get-RecycleBinBreakdown {
    $ActiveSidInfo = Get-ActiveSystemSids
    $CurrentUserPaths = New-Object 'System.Collections.Generic.List[string]'
    $OrphanedEntries = New-Object 'System.Collections.Generic.List[PSObject]'
    $OtherActiveEntries = New-Object 'System.Collections.Generic.List[PSObject]'

    $DriveIds = @()
    try {
        $Drives = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" -ErrorAction SilentlyContinue
        foreach ($Drive in $Drives) {
            if (-not [string]::IsNullOrWhiteSpace($Drive.DeviceID)) {
                $DriveIds += $Drive.DeviceID
            }
        }
    } catch {}
    if ($DriveIds.Count -eq 0) {
        $DriveIds = @('C:')
    }
    $DriveIds = @($DriveIds | Sort-Object -Unique)

    foreach ($DriveId in $DriveIds) {
        $BinRoot = Join-Path -Path ($DriveId + "\") -ChildPath '$Recycle.Bin'
        if (-not (Test-SafePath -LiteralPath $BinRoot -PathType Container)) {
            continue
        }

        $BinRootItem = Get-Item -LiteralPath $BinRoot -Force -ErrorAction SilentlyContinue
        if (-not $BinRootItem -or (($BinRootItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0)) {
            continue
        }

        $SidDirs = Get-ChildItem -LiteralPath $BinRoot -Directory -Force -ErrorAction SilentlyContinue
        foreach ($SidDir in $SidDirs) {
            if (($SidDir.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                continue
            }

            $SidName = $SidDir.Name
            if (-not [string]::IsNullOrWhiteSpace($ActiveSidInfo.CurrentSid) -and
                $SidName.Equals($ActiveSidInfo.CurrentSid, [System.StringComparison]::OrdinalIgnoreCase)) {
                $CurrentUserPaths.Add($SidDir.FullName)
            } elseif (Test-IsOrphanedRecycleSid -SidString $SidName -ActiveSidInfo $ActiveSidInfo) {
                $OrphanedEntries.Add([PSCustomObject]@{
                    Drive     = $DriveId
                    Sid       = $SidName
                    Path      = $SidDir.FullName
                    Bytes     = [long]0
                    FileCount = [long]0
                })
            } else {
                $OtherActiveEntries.Add([PSCustomObject]@{
                    Drive     = $DriveId
                    Sid       = $SidName
                    Path      = $SidDir.FullName
                    Bytes     = [long]0
                    FileCount = [long]0
                })
            }
        }
    }

    return [PSCustomObject]@{
        ActiveSidInfo      = $ActiveSidInfo
        CurrentUserPaths   = @($CurrentUserPaths.ToArray() | Sort-Object -Unique)
        OrphanedEntries    = $OrphanedEntries.ToArray()
        OtherActiveEntries = $OtherActiveEntries.ToArray()
    }
}

function Get-ExplorerThumbCacheFiles {
    $ExplorerDir = Join-Path -Path $env:LOCALAPPDATA -ChildPath "Microsoft\Windows\Explorer"
    if (-not (Test-SafePath -LiteralPath $ExplorerDir -PathType Container)) {
        return @()
    }
    return @(Get-ChildItem -LiteralPath $ExplorerDir -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -like "thumbcache_*.db" -or $_.Name -like "iconcache_*.db" } |
        Select-Object -ExpandProperty FullName)
}

# Xoa noi dung ben trong TargetPath ma khong bao gio di qua ReparsePoint va mac dinh giu thu muc goc TargetPath
function Remove-PathCleanly {
    param (
        [Parameter(Mandatory = $true)]
        [string]$TargetPath,
        [switch]$FilesOnly,
        [int]$MinAgeMinutes = 0,
        [switch]$IncludeProtectedItems,
        [switch]$RemoveRootIfEmpty
    )

    $Deleted = 0
    $Skipped = 0
    $FoldersDeleted = 0
    [long]$FreedBytes = 0

    # Voi INetCache, luon giu nguyen cau truc thu muc khung ben trong (IE, Low, Virtualized...)
    $PreserveSubDirs = $FilesOnly -or ($TargetPath.TrimEnd('\', '/') -match '(^|\\)INetCache$')

    $Tree = Get-SafeTreeItems -LiteralPath $TargetPath -MinAgeMinutes $MinAgeMinutes -IncludeProtectedItems:$IncludeProtectedItems
    if (-not $Tree.Exists) {
        return [PSCustomObject]@{ Deleted = 0; Skipped = 0; FoldersDeleted = 0; FreedBytes = [long]0; Exists = $false }
    }

    if ($Tree.IsFile) {
        if ($Tree.Files.Count -eq 0) {
            return [PSCustomObject]@{ Deleted = 0; Skipped = 0; FoldersDeleted = 0; FreedBytes = [long]0; Exists = $true }
        }
        $FileItem = $Tree.Files[0]
        try {
            $FileSize = [long]$FileItem.Length
            Remove-Item -LiteralPath $FileItem.FullName -Force -ErrorAction Stop
            $FreedBytes += $FileSize
            $Deleted++
        } catch {
            $Skipped++
        }
        return [PSCustomObject]@{ Deleted = $Deleted; Skipped = $Skipped; FoldersDeleted = 0; FreedBytes = $FreedBytes; Exists = $true }
    }

    foreach ($File in $Tree.Files) {
        try {
            $FileSize = [long]$File.Length
            Remove-Item -LiteralPath $File.FullName -Force -ErrorAction Stop
            $FreedBytes += $FileSize
            $Deleted++
        } catch {
            $Skipped++
        }
    }

    if (-not $PreserveSubDirs -and $Tree.Dirs.Count -gt 0) {
        # Tree.Dirs chi chua cac thu muc con ben trong TargetPath (khong chua TargetPath),
        # nen thu muc goc (%TEMP%, C:\Windows\Temp, WER\ReportArchive, Cache...) luon duoc giu nguyen
        # tru khi co co -RemoveRootIfEmpty (chi dung cho thu muc SID Recycle Bin mo coi).
        $SortedDirs = $Tree.Dirs | Sort-Object -Property { $_.FullName.Length } -Descending
        foreach ($Dir in $SortedDirs) {
            try {
                $Remaining = Get-ChildItem -LiteralPath $Dir.FullName -Force -ErrorAction SilentlyContinue
                if (-not $Remaining) {
                    Remove-Item -LiteralPath $Dir.FullName -Force -ErrorAction Stop
                    $FoldersDeleted++
                }
            } catch {}
        }
    }

    if ($RemoveRootIfEmpty -and -not $PreserveSubDirs -and $Tree.Root -and
        (($Tree.Root.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -eq 0)) {
        try {
            $RemainingRoot = Get-ChildItem -LiteralPath $Tree.Root.FullName -Force -ErrorAction SilentlyContinue
            if (-not $RemainingRoot) {
                Remove-Item -LiteralPath $Tree.Root.FullName -Force -ErrorAction Stop
                $FoldersDeleted++
            }
        } catch {}
    }

    return [PSCustomObject]@{ Deleted = $Deleted; Skipped = $Skipped; FoldersDeleted = $FoldersDeleted; FreedBytes = $FreedBytes; Exists = $true }
}

# =============================================================================
# KIEM TRA & CAP NHAT TU GITHUB RELEASES
# =============================================================================

function ConvertTo-ComparableVersion {
    param ([string]$VersionText)

    if ([string]::IsNullOrWhiteSpace($VersionText)) { return $null }
    $Clean = $VersionText.Trim() -replace '^[vV]', ''
    $Clean = ($Clean -split '[-+]')[0]
    if ($Clean -match '^\d+$') { $Clean = "$Clean.0.0" }
    elseif ($Clean -match '^\d+\.\d+$') { $Clean = "$Clean.0" }

    try {
        return [version]$Clean
    } catch {
        return $null
    }
}

function Invoke-GitHubAutoUpdate {
    param (
        [Parameter(Mandatory = $true)]
        [string]$Repo,
        [Parameter(Mandatory = $true)]
        [string]$CurrentVersion,
        [Parameter(Mandatory = $true)]
        [string]$RepoRelativePath,
        [string]$AssetName = "",
        [switch]$AutoApply
    )

    if ($SkipUpdateCheck -or [string]::IsNullOrWhiteSpace($PSCommandPath)) {
        return
    }

    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch {}

    $ApiUrl = "https://api.github.com/repos/$Repo/releases/latest"
    $Headers = @{
        "User-Agent" = "WindowsTrashRemover/$CurrentVersion"
        "Accept"     = "application/vnd.github+json"
    }

    Write-Host "[Update] Dang kiem tra ban cap nhat tren GitHub ($Repo)..." -ForegroundColor DarkCyan

    $Release = $null
    try {
        $Release = Invoke-RestMethod -Uri $ApiUrl -Headers $Headers -TimeoutSec 5 -ErrorAction Stop
    } catch {
        Write-Host "[Update] Khong the ket noi GitHub hoac chua co Release. Tiep tuc chay ban hien tai (v$CurrentVersion)." -ForegroundColor DarkGray
        return
    }

    if (-not $Release -or [string]::IsNullOrWhiteSpace($Release.tag_name)) {
        return
    }

    $LatestTag = $Release.tag_name.Trim()
    $CurrentVerObj = ConvertTo-ComparableVersion -VersionText $CurrentVersion
    $LatestVerObj = ConvertTo-ComparableVersion -VersionText $LatestTag

    if (-not $CurrentVerObj -or -not $LatestVerObj) {
        return
    }

    if ($LatestVerObj -le $CurrentVerObj) {
        Write-Host "[Update] Dang su dung phien ban moi nhat (v$CurrentVersion)." -ForegroundColor DarkGray
        return
    }

    Write-Host "=================================================" -ForegroundColor Yellow
    Write-Host " PHAT HIEN PHIEN BAN MOI: $LatestTag (Hien tai: v$CurrentVersion)" -ForegroundColor Yellow
    if (-not [string]::IsNullOrWhiteSpace($Release.name)) {
        Write-Host " Ten ban phat hanh: $($Release.name)" -ForegroundColor White
    }
    Write-Host "=================================================" -ForegroundColor Yellow

    if (-not $AutoApply) {
        $Answer = Read-Host "Ban co muon tai va cap nhat len $LatestTag ngay bay gio khong? (Y/N)"
        if ($Answer -notmatch '^[yY]$') {
            Write-Host "[Update] Da bo qua cap nhat. Tiep tuc chay ban v$CurrentVersion." -ForegroundColor Gray
            return
        }
    } else {
        Write-Host "[Update] Che do Auto: Dang tu dong tai ban cap nhat $LatestTag..." -ForegroundColor Cyan
    }

    $DownloadUrl = $null
    if (-not [string]::IsNullOrWhiteSpace($AssetName) -and $Release.assets) {
        $MatchedAsset = $Release.assets | Where-Object { $_.name -eq $AssetName } | Select-Object -First 1
        if ($MatchedAsset -and -not [string]::IsNullOrWhiteSpace($MatchedAsset.browser_download_url)) {
            $DownloadUrl = $MatchedAsset.browser_download_url
        }
    }
    if ([string]::IsNullOrWhiteSpace($DownloadUrl)) {
        $DownloadUrl = "https://raw.githubusercontent.com/$Repo/$LatestTag/$RepoRelativePath"
    }

    $TempFile = Join-Path -Path $env:TEMP -ChildPath ("WTR_Update_" + [Guid]::NewGuid().ToString("N") + ".ps1")

    try {
        Invoke-WebRequest -Uri $DownloadUrl -Headers $Headers -OutFile $TempFile -UseBasicParsing -TimeoutSec 15 -ErrorAction Stop

        if (-not (Test-Path -LiteralPath $TempFile -PathType Leaf)) {
            throw "Khong tim thay file tam sau khi tai."
        }

        $FileInfo = Get-Item -LiteralPath $TempFile -ErrorAction Stop
        if ($FileInfo.Length -lt 1000) {
            throw "File tai ve qua nho ($($FileInfo.Length) bytes), co the khong hop le."
        }

        $Tokens = $null
        $ParseErrors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($TempFile, [ref]$Tokens, [ref]$ParseErrors)
        if ($ParseErrors -and $ParseErrors.Count -gt 0) {
            throw "File tai ve co loi cu phap PowerShell ($($ParseErrors[0].Message))."
        }

        Copy-Item -LiteralPath $TempFile -Destination $PSCommandPath -Force -ErrorAction Stop
        Write-Host "[Update] Cap nhat len $LatestTag thanh cong! Dang khoi chay lai ban moi..." -ForegroundColor Green
        Start-Sleep -Seconds 1
    } catch {
        Write-Host "[Update] Cap nhat that bai: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "[Update] Tiep tuc chay phien ban hien tai (v$CurrentVersion)." -ForegroundColor Yellow
        return
    } finally {
        if (Test-Path -LiteralPath $TempFile) {
            Remove-Item -LiteralPath $TempFile -Force -ErrorAction SilentlyContinue
        }
    }

    & $PSCommandPath -Relaunched -SkipUpdateCheck
    exit $LASTEXITCODE
}

# Kiem tra cap nhat 1 lan khi khoi dong (Manual Mode: hoi xac nhan Y/N)
Clear-Host
Invoke-GitHubAutoUpdate -Repo $GitHubRepo -CurrentVersion $ScriptVersion -RepoRelativePath $ScriptRepoRelativePath -AssetName "Clean-WindowsCache-Manual.ps1"

# =============================================================================
# VONG LAP GIAO DIEN CHINH
# =============================================================================

while ($true) {
    Clear-Host

    $Banner = @'
           ___    _     ___   _  _   ___         
          / __|  /_\   / __| | || | | __|        
         | (__  / _ \ | (__  | __ | | _|         
          \___|/_/ \_\ \___| |_||_| |___|        
   ___   _      ___    _     _  _   ___   ___    
  / __| | |    | __|  /_\   | \| | | __| | _ \   
 | (__  | |__  | _|  / _ \  | .` | | _|  |   /   
  \___| |____| |___|/_/ \_\ |_|\_| |___| |_|_\   
                                                 
  WINDOWS, BROWSER & APPLICATION CACHE CLEANER   
'@
    Write-Host $Banner -ForegroundColor Cyan
    Write-Host "=================================================" -ForegroundColor Cyan

    # Hien thi thong tin he thong
    try {
        $OS = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
        $CPU = Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue
        $CS = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue

        $OSName = if ($OS) { $OS.Caption } else { "Unknown" }
        $CPUName = if ($CPU) { ($CPU.Name -join ", ") } else { "Unknown" }
        $RAMGB = if ($CS) { [math]::Round($CS.TotalPhysicalMemory / 1GB, 2) } else { 0 }

        Write-Host "               THONG TIN HE THONG                " -ForegroundColor Yellow
        Write-Host "=================================================" -ForegroundColor Cyan
        Write-Host "Phien ban   : " -NoNewline; Write-Host "v$ScriptVersion (Manual Mode)" -ForegroundColor Cyan
        Write-Host "May tinh    : " -NoNewline; Write-Host $env:COMPUTERNAME -ForegroundColor White
        Write-Host "He dieu hanh: " -NoNewline; Write-Host $OSName -ForegroundColor White
        Write-Host "CPU         : " -NoNewline; Write-Host $CPUName -ForegroundColor White
        Write-Host "RAM         : " -NoNewline; Write-Host "$RAMGB GB" -ForegroundColor White

        $Drives = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" -ErrorAction SilentlyContinue
        if ($Drives) {
            Write-Host "O cung      : " -NoNewline
            $driveStrings = @()
            foreach ($drive in $Drives) {
                $free = [math]::Round($drive.FreeSpace / 1GB, 1)
                $total = [math]::Round($drive.Size / 1GB, 1)
                $driveStrings += "$($drive.DeviceID) ($free GB / $total GB)"
            }
            Write-Host ($driveStrings -join "  |  ") -ForegroundColor White
        }
        Write-Host "=================================================" -ForegroundColor Cyan
    } catch {}

    # 3. Phat hien cac thu muc muc tieu
    Write-Host "Dang quet cau truc AppData an toan (Cache, GPU/Shader, Crashpad, Logs)..." -ForegroundColor Yellow
    $AppDataScan = Get-AppDataCategorizedFolders

    $BrowserAndAppCaches = @()
    $BrowserAndAppCaches += $AppDataScan.Cache

    # Firefox dung ten cache rieng (cache2/startupCache)
    foreach ($FirefoxProfileRoot in @("$env:APPDATA\Mozilla\Firefox\Profiles", "$env:LOCALAPPDATA\Mozilla\Firefox\Profiles")) {
        if (Test-SafePath -LiteralPath $FirefoxProfileRoot -PathType Container) {
            $FirefoxProfiles = Get-ChildItem -LiteralPath $FirefoxProfileRoot -Directory -Force -ErrorAction SilentlyContinue
            foreach ($Profile in $FirefoxProfiles) {
                if (($Profile.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
                $BrowserAndAppCaches += (Join-Path -Path $Profile.FullName -ChildPath "cache2")
                $BrowserAndAppCaches += (Join-Path -Path $Profile.FullName -ChildPath "startupCache")
            }
        }
    }
    $BrowserAndAppCaches = @($BrowserAndAppCaches | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)

    Write-Host "  -> Tim thay: $($BrowserAndAppCaches.Count) Cache | $($AppDataScan.Crashpad.Count) Crashpad | $($AppDataScan.Logs.Count) App Logs" -ForegroundColor Gray

    # Crash dumps & WER (tro thang vao 3 thu muc con cua WER de giu nguyen cau truc va ACL cua WerSvc)
    $AppCrashPaths = @()
    $AppCrashPaths += $AppDataScan.Crashpad
    $AppCrashPaths += @(
        "$env:LOCALAPPDATA\CrashDumps",
        "C:\Windows\LiveKernelReports",
        "C:\ProgramData\Microsoft\Windows\WER\ReportArchive",
        "C:\ProgramData\Microsoft\Windows\WER\ReportQueue",
        "C:\ProgramData\Microsoft\Windows\WER\Temp"
    )
    $AppCrashPaths = @($AppCrashPaths | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)

    # Electron *-updater\pending va Discord old packages
    $ElectronPendingItems = @(Get-ElectronPendingUpdaterFolders)
    $DiscordOldPkgTargets = @(Get-DiscordOldPackageTargets)
    $UpdaterScanPaths = @($ElectronPendingItems | ForEach-Object { $_.PendingPath }) + $DiscordOldPkgTargets

    # Windows System Logs (bo qua C:\Windows\Panther va C:\Windows\System32\LogFiles)
    $WindowsLogPaths = @(
        "C:\Windows\Logs\CBS",
        "C:\Windows\Logs\WindowsUpdate",
        "C:\Windows\Logs\DISM"
    )

    # GPU Shader Cache (NVIDIA / AMD / DirectX - khong bao gom NVIDIA Downloader)
    $GpuShaderPaths = @(
        "$env:USERPROFILE\AppData\LocalLow\NVIDIA\PerDriverVersion\DXCache",
        "$env:LOCALAPPDATA\NVIDIA\GLCache",
        "$env:LOCALAPPDATA\NVIDIA\DXCache",
        "$env:LOCALAPPDATA\D3DSCache",
        "$env:LOCALAPPDATA\AMD\DxCache",
        "$env:LOCALAPPDATA\AMD\GLCache",
        "C:\ProgramData\NVIDIA Corporation\NV_Cache"
    )

    # Dev & Package Manager Cache (pnpm va uv xu ly an toan bang lenh prune rieng)
    $DevCachePaths = @(
        "$env:LOCALAPPDATA\npm-cache",
        "$env:APPDATA\npm-cache",
        "$env:LOCALAPPDATA\pip\cache",
        "$env:LOCALAPPDATA\NuGet\v3-cache",
        "$env:LOCALAPPDATA\Yarn\Cache"
    )

    $RecycleScan = Get-RecycleBinBreakdown
    $RecycleBinPaths = @($RecycleScan.CurrentUserPaths)
    $OrphanRecycleEntries = @($RecycleScan.OrphanedEntries)
    $OrphanRecyclePaths = @($OrphanRecycleEntries | ForEach-Object { $_.Path })
    $OrphanDriveCount = @($OrphanRecycleEntries | Select-Object -ExpandProperty Drive -Unique).Count
    $OrphanCatName = if ($OrphanRecycleEntries.Count -gt 0) {
        "[Tuy chon] Recycle Bin mo coi (SID Windows cu: $($OrphanRecycleEntries.Count) thu muc / $OrphanDriveCount o dia)"
    } else {
        "[Tuy chon] Recycle Bin mo coi (SID Windows cu - Khong phat hien)"
    }

    $ExplorerThumbFiles = @(Get-ExplorerThumbCacheFiles)

    # Danh sach 17 danh muc
    $AllFolders = @(
        [PSCustomObject]@{ ID = 1;  SafeAuto = $true;  MinAge = 0;  Action = "Standard";      Name = "Browser & App Cache (Cache, Code/GPU/Shader, INetCache, Firefox)"; Path = $BrowserAndAppCaches },
        [PSCustomObject]@{ ID = 2;  SafeAuto = $true;  MinAge = 0;  Action = "Standard";      Name = "App Crash Dumps & WER (Dynamic Crashpad, CrashDumps, LiveKernelReports, WER)"; Path = $AppCrashPaths },
        [PSCustomObject]@{ ID = 3;  SafeAuto = $true;  MinAge = 0;  Action = "Updater";       Name = "App Updater Cache (Electron *-updater\pending, Discord old packages)"; Path = $UpdaterScanPaths },
        [PSCustomObject]@{ ID = 4;  SafeAuto = $true;  MinAge = 60; Action = "Standard";      Name = "User Temp (%TEMP% - chi xoa file cu hon 60 phut)"; Path = @("$env:TEMP") },
        [PSCustomObject]@{ ID = 5;  SafeAuto = $true;  MinAge = 60; Action = "Standard";      Name = "Windows Temp (C:\Windows\Temp - chi xoa file cu hon 60 phut)"; Path = @("C:\Windows\Temp") },
        [PSCustomObject]@{ ID = 6;  SafeAuto = $true;  MinAge = 0;  Action = "WinUpdate";     Name = "Windows Update & Delivery Optimization Cache"; Path = @("C:\Windows\SoftwareDistribution\Download") },
        [PSCustomObject]@{ ID = 7;  SafeAuto = $true;  MinAge = 0;  Action = "FilesOnly";     Name = "Windows System Logs (CBS, WindowsUpdate, DISM - giu Panther & LogFiles)"; Path = $WindowsLogPaths },
        [PSCustomObject]@{ ID = 8;  SafeAuto = $true;  MinAge = 0;  Action = "Standard";      Name = "Windows Crash Dumps (MEMORY.DMP, Minidump)"; Path = @("C:\Windows\MEMORY.DMP", "C:\Windows\Minidump") },
        [PSCustomObject]@{ ID = 9;  SafeAuto = $true;  MinAge = 0;  Action = "Recycle";       Name = "Recycle Bin (Tai khoan hien tai - Tat ca cac o dia)"; Path = $RecycleBinPaths },
        [PSCustomObject]@{ ID = 10; SafeAuto = $false; MinAge = 0;  Action = "OrphanRecycle"; Name = $OrphanCatName; Path = $OrphanRecyclePaths },
        [PSCustomObject]@{ ID = 11; SafeAuto = $false; MinAge = 0;  Action = "FilesOnly";     Name = "[Tuy chon] App Logs trong AppData (Chi xoa file, giu thu muc Logs)"; Path = $AppDataScan.Logs },
        [PSCustomObject]@{ ID = 12; SafeAuto = $false; MinAge = 0;  Action = "GpuShader";     Name = "[Tuy chon] GPU Shader Cache (NVIDIA DXCache/GLCache, AMD, D3DSCache)"; Path = $GpuShaderPaths },
        [PSCustomObject]@{ ID = 13; SafeAuto = $false; MinAge = 0;  Action = "DevCache";      Name = "[Tuy chon] Dev Cache (npm, pip, NuGet, yarn + pnpm/uv prune)"; Path = $DevCachePaths },
        [PSCustomObject]@{ ID = 14; SafeAuto = $false; MinAge = 0;  Action = "Explorer";      Name = "[Tuy chon] Explorer Thumbcache & Iconcache (Co tuy chon restart Explorer)"; Path = $ExplorerThumbFiles },
        [PSCustomObject]@{ ID = 15; SafeAuto = $false; MinAge = 0;  Action = "DISM";          Name = "[Tuy chon] DISM WinSxS Cleanup (Dism /StartComponentCleanup)"; Path = @() },
        [PSCustomObject]@{ ID = 16; SafeAuto = $false; MinAge = 0;  Action = "InfoWinOld";    Name = "[Tham khao] Windows.old (Nen don bang Disk Cleanup / cleanmgr.exe)"; Path = @("C:\Windows.old") },
        [PSCustomObject]@{ ID = 17; SafeAuto = $false; MinAge = 0;  Action = "InfoHiber";     Name = "[Tham khao] Hibernation File (hiberfil.sys)"; Path = @("C:\hiberfil.sys") }
    )

    $TotalCatCount = $AllFolders.Count
    Write-Host "`nDANG QUET DUNG LUONG TREN $TotalCatCount DANH MUC..." -ForegroundColor Yellow
    [long]$TotalScannedBytes = 0
    $ScannedFilePaths = @{}

    foreach ($Folder in $AllFolders) {
        [long]$CategoryBytes = 0
        [long]$CategoryFiles = 0

        Write-Progress -Activity "Quet $TotalCatCount danh muc co the don dep" `
            -Status "Danh muc $($Folder.ID)/$TotalCatCount - $($Folder.Name)" `
            -PercentComplete ([int](($Folder.ID / $TotalCatCount) * 100))

        if ($Folder.Action -eq "DISM") {
            $Folder | Add-Member -MemberType NoteProperty -Name ScannedBytes -Value ([long]0) -Force
            $Folder | Add-Member -MemberType NoteProperty -Name ScannedFiles -Value ([long]0) -Force
            $Folder | Add-Member -MemberType NoteProperty -Name SizeLabel -Value "Chay lenh DISM" -Force
            continue
        }

        if ($Folder.Action -eq "OrphanRecycle") {
            foreach ($OrphanEntry in $OrphanRecycleEntries) {
                [long]$EntryBytes = 0
                [long]$EntryFiles = 0
                foreach ($ScannedFile in (Get-CleanableFiles -Path $OrphanEntry.Path -IncludeProtectedItems)) {
                    if (-not $ScannedFilePaths.ContainsKey($ScannedFile.FullName)) {
                        $EntryBytes += [long]$ScannedFile.Length
                        $EntryFiles++
                        $ScannedFilePaths[$ScannedFile.FullName] = $true
                    }
                }
                $OrphanEntry.Bytes = $EntryBytes
                $OrphanEntry.FileCount = $EntryFiles
                $CategoryBytes += $EntryBytes
                $CategoryFiles += $EntryFiles
            }
        } else {
            foreach ($Path in @($Folder.Path)) {
                if ([string]::IsNullOrWhiteSpace($Path)) { continue }
                foreach ($ScannedFile in (Get-CleanableFiles -Path $Path -MinAgeMinutes $Folder.MinAge)) {
                    if (-not $ScannedFilePaths.ContainsKey($ScannedFile.FullName)) {
                        $CategoryBytes += [long]$ScannedFile.Length
                        $CategoryFiles++
                        $ScannedFilePaths[$ScannedFile.FullName] = $true
                    }
                }
            }
        }

        $Folder | Add-Member -MemberType NoteProperty -Name ScannedBytes -Value $CategoryBytes -Force
        $Folder | Add-Member -MemberType NoteProperty -Name ScannedFiles -Value $CategoryFiles -Force
        $Folder | Add-Member -MemberType NoteProperty -Name SizeLabel -Value (Format-ByteSize -Bytes $CategoryBytes) -Force

        if ($Folder.Action -notlike "Info*") {
            $TotalScannedBytes += $CategoryBytes
        }
    }

    # Kiem tra nhanh dung luong Recycle Bin cua SYSTEM (S-1-5-18) / tai khoan hop le khac (chi de bao cao minh bach, khong xoa)
    [long]$OtherActiveRecycleBytes = 0
    foreach ($OtherEntry in @($RecycleScan.OtherActiveEntries)) {
        [long]$OtherEntryBytes = 0
        [long]$OtherEntryFiles = 0
        foreach ($ScannedFile in (Get-CleanableFiles -Path $OtherEntry.Path)) {
            $OtherEntryBytes += [long]$ScannedFile.Length
            $OtherEntryFiles++
        }
        $OtherEntry.Bytes = $OtherEntryBytes
        $OtherEntry.FileCount = $OtherEntryFiles
        $OtherActiveRecycleBytes += $OtherEntryBytes
    }

    Write-Progress -Activity "Quet $TotalCatCount danh muc co the don dep" -Completed
    $TotalScanFormatted = Format-ByteSize -Bytes $TotalScannedBytes

    Write-Host "`nTONG DUNG LUONG CO THE DON (CHUA TINH DISM / PNPM / MUC THAM KHAO): " -NoNewline
    Write-Host $TotalScanFormatted -ForegroundColor Green
    if ($OrphanRecycleEntries.Count -gt 0 -or $OtherActiveRecycleBytes -gt 0) {
        $CurRecCat = $AllFolders | Where-Object { $_.Action -eq "Recycle" } | Select-Object -First 1
        $OrphRecCat = $AllFolders | Where-Object { $_.Action -eq "OrphanRecycle" } | Select-Object -First 1
        $RecSummaryParts = @(
            "Tai khoan hien tai: $(Format-ByteSize -Bytes $CurRecCat.ScannedBytes)",
            "SID mo coi (Windows cu): $(Format-ByteSize -Bytes $OrphRecCat.ScannedBytes)"
        )
        if ($OtherActiveRecycleBytes -gt 0) {
            $RecSummaryParts += "SYSTEM/User khac (khong don): $(Format-ByteSize -Bytes $OtherActiveRecycleBytes)"
        }
        Write-Host ("  -> Phan tach Recycle Bin: " + ($RecSummaryParts -join " | ")) -ForegroundColor Gray
    }
    Write-Host "=================================================" -ForegroundColor Cyan
    Write-Host "`nChon danh muc ban muon don dep:" -ForegroundColor Yellow
    foreach ($Folder in $AllFolders) {
        $Color = if ($Folder.SafeAuto) { "Cyan" } elseif ($Folder.Action -like "Info*") { "DarkGray" } else { "Yellow" }
        Write-Host ("{0,2}. {1} [{2}]" -f $Folder.ID, $Folder.Name, $Folder.SizeLabel) -ForegroundColor $Color
    }
    $MaxCleanableID = ($AllFolders | Where-Object { $_.Action -notlike "Info*" } | Measure-Object -Property ID -Maximum).Maximum
    Write-Host " A. Don nhanh cac muc an toan (Muc 1 -> 9)" -ForegroundColor Green
    Write-Host "ALL. Tat ca cac muc co the don (Muc 1 -> $MaxCleanableID)" -ForegroundColor Magenta
    Write-Host " R. Reload / Quet lai he thong" -ForegroundColor Cyan
    Write-Host " 0. Thoat chuong trinh" -ForegroundColor Cyan

    $Choice = Read-Host "`nNhap lua chon cua ban (vd: 1,3,10 | A | ALL | R | 0)"

    if ($Choice -match '^[Rr]$') {
        continue
    }

    if ($Choice -eq '0') {
        Write-Host "Da thoat chuong trinh. Tam biet!" -ForegroundColor Yellow
        Start-Sleep -Seconds 2
        exit
    }

    $TargetCategories = @()
    $TrimmedChoice = $Choice.Trim()

    if ($TrimmedChoice -match '^[Aa]$') {
        $TargetCategories = @($AllFolders | Where-Object { $_.SafeAuto })
    } elseif ($TrimmedChoice -match '^[Aa][Ll][Ll]$') {
        $TargetCategories = @($AllFolders | Where-Object { $_.Action -notlike "Info*" })
    } else {
        $SelectedIDs = @($TrimmedChoice -split ',' | ForEach-Object { $_.Trim() })
        foreach ($ID in $SelectedIDs) {
            $Folder = $AllFolders | Where-Object { "$($_.ID)" -eq $ID } | Select-Object -First 1
            if ($Folder) {
                $TargetCategories += $Folder
            }
        }
    }

    if ($TargetCategories.Count -eq 0) {
        Write-Host "Khong co danh muc nao hop le duoc chon." -ForegroundColor Yellow
        Start-Sleep -Seconds 1
        continue
    }

    # Hien thi canh bao rieng theo tung nhom duoc chon
    Write-Host ""
    if (@($TargetCategories | Where-Object { $_.ID -eq 1 }).Count -gt 0) {
        Write-Host "[Luu y] Muc 1: Nen dong trinh duyet va ung dung dang chay truoc khi xoa cache." -ForegroundColor Yellow
    }
    $SelectedOrphanCat = $TargetCategories | Where-Object { $_.Action -eq "OrphanRecycle" } | Select-Object -First 1
    if ($SelectedOrphanCat) {
        if ($OrphanRecycleEntries.Count -gt 0) {
            Write-Host "[Luu y] Muc $($SelectedOrphanCat.ID) (Recycle Bin mo coi - SID Windows cu):" -ForegroundColor Yellow
            Write-Host "        Cac thu muc sau khong thuoc bat ky tai khoan nao tren ban Windows hien tai (XOA VINH VIEN):" -ForegroundColor Yellow
            $GroupedByDrive = $OrphanRecycleEntries | Group-Object -Property Drive | Sort-Object -Property Name
            foreach ($Grp in $GroupedByDrive) {
                [long]$DriveBytes = 0
                [long]$DriveFiles = 0
                foreach ($Item in $Grp.Group) {
                    $DriveBytes += [long]$Item.Bytes
                    $DriveFiles += [long]$Item.FileCount
                }
                Write-Host ("        - O {0}\ : {1} SID cu ({2} | {3} files)" -f $Grp.Name, $Grp.Count, (Format-ByteSize -Bytes $DriveBytes), $DriveFiles) -ForegroundColor White
            }
            $NonEmptyOrphans = @($OrphanRecycleEntries | Where-Object { $_.Bytes -gt 0 } | Sort-Object -Property Bytes -Descending)
            if ($NonEmptyOrphans.Count -gt 0) {
                Write-Host "        Chi tiet cac SID co du lieu lon nhat:" -ForegroundColor Gray
                $TopOrphans = @($NonEmptyOrphans | Select-Object -First 10)
                foreach ($TopItem in $TopOrphans) {
                    Write-Host ("          * {0} [{1} | {2} files]" -f $TopItem.Path, (Format-ByteSize -Bytes $TopItem.Bytes), $TopItem.FileCount) -ForegroundColor Gray
                }
                if ($NonEmptyOrphans.Count -gt 10) {
                    Write-Host ("          ... va {0} SID khac co du lieu." -f ($NonEmptyOrphans.Count - 10)) -ForegroundColor DarkGray
                }
            }
        } else {
            Write-Host "[Luu y] Muc $($SelectedOrphanCat.ID): Khong phat hien thu muc Recycle Bin mo coi nao." -ForegroundColor Gray
        }
    }
    $SelectedGpuCat = $TargetCategories | Where-Object { $_.Action -eq "GpuShader" } | Select-Object -First 1
    if ($SelectedGpuCat) {
        Write-Host "[Luu y] Muc $($SelectedGpuCat.ID) (GPU Shader Cache): Lan dau mo lai game co the hoi giat nhe de compile lai shader." -ForegroundColor Yellow
    }
    $SelectedDevCat = $TargetCategories | Where-Object { $_.Action -eq "DevCache" } | Select-Object -First 1
    if ($SelectedDevCat) {
        Write-Host "[Luu y] Muc $($SelectedDevCat.ID) (Dev Cache): pnpm store prune va uv cache prune chi don goi khong con tham chieu, khong xoa het store." -ForegroundColor Yellow
    }
    $SelectedDismCat = $TargetCategories | Where-Object { $_.Action -eq "DISM" } | Select-Object -First 1
    if ($SelectedDismCat) {
        Write-Host "[Luu y] Muc $($SelectedDismCat.ID) (DISM WinSxS): Qua trinh nay co the mat 1-5 phut." -ForegroundColor Yellow
    }
    $SelectedWinOldCat = $TargetCategories | Where-Object { $_.Action -eq "InfoWinOld" } | Select-Object -First 1
    if ($SelectedWinOldCat) {
        Write-Host "[Luu y] Muc $($SelectedWinOldCat.ID) (Windows.old): Khong xoa bang Remove-Item; hay dung cleanmgr.exe (Clean up system files) hoac Settings > Storage > Temporary files." -ForegroundColor Yellow
    }
    $SelectedHiberCat = $TargetCategories | Where-Object { $_.Action -eq "InfoHiber" } | Select-Object -First 1
    if ($SelectedHiberCat) {
        Write-Host "[Luu y] Muc $($SelectedHiberCat.ID) (hiberfil.sys): Chi tham khao; muon giai phong hay chay: powercfg /hibernate off" -ForegroundColor Yellow
    }

    [long]$SelectedBytes = 0
    foreach ($Cat in $TargetCategories) {
        if ($Cat.Action -notlike "Info*") {
            $SelectedBytes += [long]$Cat.ScannedBytes
        }
    }
    Write-Host "`nUoc tinh dung luong co the giai phong: " -NoNewline
    Write-Host (Format-ByteSize -Bytes $SelectedBytes) -ForegroundColor Green

    $Confirm = Read-Host "`nBan co chac chan muon thuc hien don dep cac danh muc da chon? (Y/N)"
    if ($Confirm -notmatch '^[Yy]$') {
        Write-Host "Da huy thao tac don dep." -ForegroundColor Yellow
        Start-Sleep -Seconds 1
        continue
    }

    # Xac nhan rieng cho Muc Recycle Bin mo coi (SID Windows cu)
    $ConfirmOrphanRecycle = $false
    if ($SelectedOrphanCat -and $OrphanRecycleEntries.Count -gt 0) {
        $AnsOrphan = Read-Host "Muc $($SelectedOrphanCat.ID): Xac nhan XOA VINH VIEN $($OrphanRecycleEntries.Count) thu muc Recycle Bin mo coi ($(Format-ByteSize -Bytes $SelectedOrphanCat.ScannedBytes))? (Y/N)"
        if ($AnsOrphan -match '^[Yy]$') {
            $ConfirmOrphanRecycle = $true
        }
    }

    # Hoi rieng tuy chon restart Explorer neu nguoi dung chon Muc Explorer
    $RestartExplorerForThumb = $false
    $SelectedExplorerCat = $TargetCategories | Where-Object { $_.Action -eq "Explorer" } | Select-Object -First 1
    if ($SelectedExplorerCat) {
        $AnsExp = Read-Host "Muc $($SelectedExplorerCat.ID): Ban co muon tam tat & khoi dong lai explorer.exe de xoa sach thumbcache/iconcache? (Y/N)"
        if ($AnsExp -match '^[Yy]$') {
            $RestartExplorerForThumb = $true
        }
    }

    Write-Host "`nBat dau don dep he thong...`n" -ForegroundColor Cyan

    [long]$TotalBytesFreed = 0
    $TotalFilesDeleted = 0
    $TotalFilesSkipped = 0
    $TotalFoldersDeleted = 0

    foreach ($Category in $TargetCategories) {
        Write-Host "=== [$($Category.ID)] $($Category.Name) ===" -ForegroundColor Magenta

        switch ($Category.Action) {
            "InfoWinOld" {
                Write-Host "  -> Bo qua C:\Windows.old: De tranh loi quyen TrustedInstaller va hong Rollback, hay mo 'cleanmgr.exe' -> 'Clean up system files' de don an toan.`n" -ForegroundColor Yellow
            }

            "InfoHiber" {
                Write-Host "  -> Bo qua hiberfil.sys: Windows quan ly file nay; tat Hibernate bang 'powercfg /hibernate off' neu muon giai phong.`n" -ForegroundColor Yellow
            }

            "Recycle" {
                [long]$BinBefore = $Category.ScannedBytes
                Write-Host "  -> Dang don Recycle Bin cua tai khoan hien tai tren tat ca cac o dia (Clear-RecycleBin)..." -ForegroundColor Cyan
                try {
                    Clear-RecycleBin -Force -ErrorAction SilentlyContinue
                    [long]$BinAfter = 0
                    foreach ($BinPath in $RecycleBinPaths) {
                        foreach ($F in (Get-CleanableFiles -Path $BinPath)) {
                            $BinAfter += [long]$F.Length
                        }
                    }
                    $BinFreed = [math]::Max([long]0, ($BinBefore - $BinAfter))
                    $TotalBytesFreed += $BinFreed
                    Write-Host "  -> Hoan tat don Recycle Bin | Giai phong uoc tinh: $(Format-ByteSize -Bytes $BinFreed)`n" -ForegroundColor Green
                } catch {
                    Write-Host "  -> Khong the don Recycle Bin: $($_.Exception.Message)`n" -ForegroundColor Yellow
                }
            }

            "OrphanRecycle" {
                if ($OrphanRecycleEntries.Count -eq 0) {
                    Write-Host "  -> Khong phat hien thu muc Recycle Bin mo coi nao.`n" -ForegroundColor Gray
                    break
                }
                if (-not $ConfirmOrphanRecycle) {
                    Write-Host "  -> Da bo qua Recycle Bin mo coi theo lua chon cua ban.`n" -ForegroundColor Yellow
                    break
                }

                [long]$OrphanFreedTotal = 0
                $OrphanDeletedTotal = 0
                $OrphanSkippedTotal = 0
                $OrphanFoldersRemoved = 0

                foreach ($OrphanEntry in $OrphanRecycleEntries) {
                    # Kiem tra an toan kep truoc khi xoa: phai la duong dan X:\$Recycle.Bin\<OrphanSID>
                    if ($OrphanEntry.Path -notmatch '^[A-Za-z]:\\\$Recycle\.Bin\\S-1-(5-21|12-1)-\d+-\d+-\d+-\d+$') {
                        Write-Host "  [!] Bo qua duong dan khong hop le: $($OrphanEntry.Path)" -ForegroundColor Yellow
                        continue
                    }
                    if (-not (Test-IsOrphanedRecycleSid -SidString $OrphanEntry.Sid -ActiveSidInfo $RecycleScan.ActiveSidInfo)) {
                        Write-Host "  [!] Bo qua SID dang hoat dong: $($OrphanEntry.Path)" -ForegroundColor Yellow
                        continue
                    }
                    if (Test-SafePath -LiteralPath $OrphanEntry.Path -PathType Container) {
                        Write-Host ("  [*] Dang don SID cu: {0} [{1}]" -f $OrphanEntry.Path, (Format-ByteSize -Bytes $OrphanEntry.Bytes)) -ForegroundColor Cyan
                        $Res = Remove-PathCleanly -TargetPath $OrphanEntry.Path -IncludeProtectedItems -RemoveRootIfEmpty
                        $TotalBytesFreed += $Res.FreedBytes
                        $TotalFilesDeleted += $Res.Deleted
                        $TotalFilesSkipped += $Res.Skipped
                        $TotalFoldersDeleted += $Res.FoldersDeleted
                        $OrphanFreedTotal += $Res.FreedBytes
                        $OrphanDeletedTotal += $Res.Deleted
                        $OrphanSkippedTotal += $Res.Skipped
                        $OrphanFoldersRemoved += $Res.FoldersDeleted
                        Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked/ACL): $($Res.Skipped) files | Da xoa $($Res.FoldersDeleted) thu muc" -ForegroundColor Gray
                    }
                }
                Write-Host "  -> Hoan tat don Recycle Bin mo coi | Giai phong: $(Format-ByteSize -Bytes $OrphanFreedTotal) ($OrphanDeletedTotal files, $OrphanFoldersRemoved folders, bo qua $OrphanSkippedTotal files)`n" -ForegroundColor Green
            }

            "WinUpdate" {
                $WuaSvc = Get-Service -Name wuauserv -ErrorAction SilentlyContinue
                $BitsSvc = Get-Service -Name bits -ErrorAction SilentlyContinue
                $WasWuaRunning = ($WuaSvc -and $WuaSvc.Status -eq 'Running')
                $WasBitsRunning = ($BitsSvc -and $BitsSvc.Status -eq 'Running')

                try {
                    if ($WasWuaRunning -or $WasBitsRunning) {
                        Write-Host "  -> Tam dung dich vu Windows Update dang chay..." -ForegroundColor Yellow
                        if ($WasWuaRunning) { Stop-Service -Name wuauserv -Force -ErrorAction SilentlyContinue }
                        if ($WasBitsRunning) { Stop-Service -Name bits -Force -ErrorAction SilentlyContinue }
                    }

                    foreach ($Folder in @($Category.Path)) {
                        if (Test-SafePath -LiteralPath $Folder) {
                            Write-Host "  [*] Dang don: $Folder" -ForegroundColor Cyan
                            $Res = Remove-PathCleanly -TargetPath $Folder
                            $TotalBytesFreed += $Res.FreedBytes
                            $TotalFilesDeleted += $Res.Deleted
                            $TotalFilesSkipped += $Res.Skipped
                            $TotalFoldersDeleted += $Res.FoldersDeleted
                            Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked): $($Res.Skipped) files" -ForegroundColor Gray
                        }
                    }
                } finally {
                    if ($WasWuaRunning) {
                        Write-Host "  -> Khoi dong lai dich vu wuauserv..." -ForegroundColor Yellow
                        Start-Service -Name wuauserv -ErrorAction SilentlyContinue
                    }
                    if ($WasBitsRunning) {
                        Write-Host "  -> Khoi dong lai dich vu bits..." -ForegroundColor Yellow
                        Start-Service -Name bits -ErrorAction SilentlyContinue
                    }
                }

                if (Get-Command Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue) {
                    Write-Host "  -> Dang chay Delete-DeliveryOptimizationCache -Force..." -ForegroundColor Cyan
                    try {
                        Delete-DeliveryOptimizationCache -Force -ErrorAction Stop | Out-Null
                        Write-Host "      Da xoa Delivery Optimization Cache thanh cong.`n" -ForegroundColor Green
                    } catch {
                        Write-Host "      Bo qua Delivery Optimization Cache: $($_.Exception.Message)`n" -ForegroundColor Yellow
                    }
                } else {
                    Write-Host "  -> Khong tim thay cmdlet Delete-DeliveryOptimizationCache tren he thong nay.`n" -ForegroundColor Gray
                }
            }

            "Updater" {
                if ($ElectronPendingItems.Count -eq 0 -and $DiscordOldPkgTargets.Count -eq 0) {
                    Write-Host "  -> Khong co file updater pending hoac goi Discord cu nao can xoa.`n" -ForegroundColor Gray
                    break
                }

                foreach ($Upd in $ElectronPendingItems) {
                    $BusyReason = Test-ElectronUpdaterBusy -UpdaterItem $Upd
                    if ($BusyReason) {
                        Write-Host "  [!] Bo qua $($Upd.PendingPath) ($BusyReason)." -ForegroundColor Yellow
                        continue
                    }
                    Write-Host "  [*] Dang don Electron pending: $($Upd.PendingPath)" -ForegroundColor Cyan
                    $Res = Remove-PathCleanly -TargetPath $Upd.PendingPath
                    $TotalBytesFreed += $Res.FreedBytes
                    $TotalFilesDeleted += $Res.Deleted
                    $TotalFilesSkipped += $Res.Skipped
                    $TotalFoldersDeleted += $Res.FoldersDeleted
                    Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked): $($Res.Skipped) files" -ForegroundColor Gray
                }

                foreach ($PkgTarget in $DiscordOldPkgTargets) {
                    Write-Host "  [*] Dang don Discord package cu: $PkgTarget" -ForegroundColor Cyan
                    $Res = Remove-PathCleanly -TargetPath $PkgTarget
                    $TotalBytesFreed += $Res.FreedBytes
                    $TotalFilesDeleted += $Res.Deleted
                    $TotalFilesSkipped += $Res.Skipped
                    $TotalFoldersDeleted += $Res.FoldersDeleted
                    Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked): $($Res.Skipped) files" -ForegroundColor Gray
                }
                Write-Host ""
            }

            "DevCache" {
                foreach ($Folder in @($Category.Path)) {
                    if (Test-SafePath -LiteralPath $Folder) {
                        Write-Host "  [*] Dang don: $Folder" -ForegroundColor Cyan
                        $Res = Remove-PathCleanly -TargetPath $Folder
                        $TotalBytesFreed += $Res.FreedBytes
                        $TotalFilesDeleted += $Res.Deleted
                        $TotalFilesSkipped += $Res.Skipped
                        $TotalFoldersDeleted += $Res.FoldersDeleted
                        Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked): $($Res.Skipped) files" -ForegroundColor Gray
                    }
                }

                # Chuyen Working Directory ve USERPROFILE de tranh cac CLI dev thao tac nham trong C:\Windows\System32
                Push-Location -LiteralPath $env:USERPROFILE -ErrorAction SilentlyContinue
                try {
                    if (Get-Command pnpm -ErrorAction SilentlyContinue) {
                        Write-Host "  -> Dang chay 'pnpm store prune' (chi don goi khong con project nao dung)..." -ForegroundColor Cyan
                        try {
                            & pnpm store prune
                            Write-Host "      Hoan tat pnpm store prune." -ForegroundColor Green
                        } catch {
                            Write-Host "      Loi khi chay pnpm store prune: $($_.Exception.Message)" -ForegroundColor Yellow
                        }
                    } else {
                        Write-Host "  -> Khong tim thay lenh pnpm trong PATH, bo qua pnpm store prune." -ForegroundColor Gray
                    }

                    if (Get-Command uv -ErrorAction SilentlyContinue) {
                        Write-Host "  -> Dang chay 'uv cache prune' (don an toan cache Python uv)..." -ForegroundColor Cyan
                        try {
                            & uv cache prune
                            Write-Host "      Hoan tat uv cache prune." -ForegroundColor Green
                        } catch {
                            Write-Host "      Loi khi chay uv cache prune: $($_.Exception.Message)" -ForegroundColor Yellow
                        }
                    }
                } finally {
                    Pop-Location -ErrorAction SilentlyContinue
                }
                Write-Host ""
            }

            "Explorer" {
                if ($ExplorerThumbFiles.Count -eq 0) {
                    Write-Host "  -> Khong tim thay file thumbcache/iconcache nao.`n" -ForegroundColor Gray
                    break
                }

                $ExplorerStopped = $false
                try {
                    if ($RestartExplorerForThumb) {
                        Write-Host "  -> Dang tam dung explorer.exe (taskkill)..." -ForegroundColor Yellow
                        & taskkill.exe /F /IM explorer.exe 2>&1 | Out-Null
                        $ExplorerStopped = $true
                        Start-Sleep -Milliseconds 600
                    }

                    $PathDeleted = 0
                    $PathSkipped = 0
                    foreach ($ThumbFile in $ExplorerThumbFiles) {
                        $Res = Remove-PathCleanly -TargetPath $ThumbFile
                        $TotalBytesFreed += $Res.FreedBytes
                        $TotalFilesDeleted += $Res.Deleted
                        $TotalFilesSkipped += $Res.Skipped
                        $PathDeleted += $Res.Deleted
                        $PathSkipped += $Res.Skipped
                    }
                    Write-Host "  -> Thanh cong: $PathDeleted files | Bo qua (Locked): $PathSkipped files" -ForegroundColor Gray
                } finally {
                    if ($ExplorerStopped -and -not (Get-Process -Name explorer -ErrorAction SilentlyContinue)) {
                        Write-Host "  -> Dang khoi dong lai Desktop Shell (explorer.exe)..." -ForegroundColor Yellow
                        Start-Process -FilePath "$env:SystemRoot\explorer.exe"
                        Start-Sleep -Seconds 1
                    }
                }
                Write-Host ""
            }

            "DISM" {
                Write-Host "  -> Dang chay: Dism.exe /online /Cleanup-Image /StartComponentCleanup" -ForegroundColor Cyan
                Write-Host "     (Vui long doi, khong dong cua so...)" -ForegroundColor Yellow
                & Dism.exe /online /Cleanup-Image /StartComponentCleanup
                Write-Host "  -> Hoan tat DISM WinSxS Cleanup (ExitCode: $LASTEXITCODE).`n" -ForegroundColor Green
            }

            "FilesOnly" {
                foreach ($Folder in @($Category.Path)) {
                    if (Test-SafePath -LiteralPath $Folder) {
                        Write-Host "  [*] Dang xoa file trong (giu thu muc goc): $Folder" -ForegroundColor Cyan
                        $Res = Remove-PathCleanly -TargetPath $Folder -FilesOnly
                        $TotalBytesFreed += $Res.FreedBytes
                        $TotalFilesDeleted += $Res.Deleted
                        $TotalFilesSkipped += $Res.Skipped
                        Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked): $($Res.Skipped) files" -ForegroundColor Gray
                    }
                }
                Write-Host ""
            }

            default {
                foreach ($Folder in @($Category.Path)) {
                    if (Test-SafePath -LiteralPath $Folder) {
                        Write-Host "  [*] Dang don: $Folder" -ForegroundColor Cyan
                        $Res = Remove-PathCleanly -TargetPath $Folder -MinAgeMinutes $Category.MinAge
                        $TotalBytesFreed += $Res.FreedBytes
                        $TotalFilesDeleted += $Res.Deleted
                        $TotalFilesSkipped += $Res.Skipped
                        $TotalFoldersDeleted += $Res.FoldersDeleted
                        Write-Host "      Thanh cong: $($Res.Deleted) files | Bo qua (Locked): $($Res.Skipped) files" -ForegroundColor Gray
                    }
                }
                Write-Host ""
            }
        }
    }

    $SizeFormatted = Format-ByteSize -Bytes $TotalBytesFreed

    Write-Host "=================================================" -ForegroundColor Cyan
    Write-Host "             TONG KET KET QUA                    " -ForegroundColor Yellow
    Write-Host "=================================================" -ForegroundColor Cyan
    Write-Host "Dung luong giai phong   : " -NoNewline; Write-Host $SizeFormatted -ForegroundColor Green
    Write-Host "So file xoa thanh cong  : " -NoNewline; Write-Host $TotalFilesDeleted -ForegroundColor Green
    Write-Host "So file tu dong bo qua  : " -NoNewline; Write-Host $TotalFilesSkipped -ForegroundColor Gray
    Write-Host "So folder xoa thanh cong: " -NoNewline; Write-Host $TotalFoldersDeleted -ForegroundColor Green
    Write-Host "=================================================`n" -ForegroundColor Cyan

    Write-Host "Hoan tat don dep!" -ForegroundColor Green
    Write-Host "Nhan Enter de quay lai giao dien chinh..." -ForegroundColor Yellow
    [void](Read-Host)
}
