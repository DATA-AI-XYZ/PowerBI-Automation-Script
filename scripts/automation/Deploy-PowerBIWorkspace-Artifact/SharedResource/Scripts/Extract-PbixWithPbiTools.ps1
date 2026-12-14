<#
.SYNOPSIS
    Extracts semantic model from PBIX file using multiple fallback methods.
    Tries: ToolList folder → .NET tool → Download → Tabular Editor → Premium Workspace → Native PowerShell.

.DESCRIPTION
    This script attempts extraction using multiple methods in order:
    1. pbi-tools from ToolList folder (repository) - requires Power BI Desktop
    2. pbi-tools as .NET global tool - requires Power BI Desktop
    3. Download pbi-tools from GitHub - requires Power BI Desktop
    4. Tabular Editor from ToolList or download - limited PBIX support
    5. Power BI Premium Workspace method - works on Microsoft-hosted agents (requires Premium)
    6. Native PowerShell extraction (zero dependencies) - limited compression support
    
    Note: Methods 1-3 require Power BI Desktop installed on the build agent.
    Method 5 (Premium Workspace) works on Microsoft-hosted agents but requires Premium capacity.
    
    Supports ZIP files in ToolList folder (extracts automatically).

.PARAMETER SourcePath
    Path to the folder containing the PBIX file.

.PARAMETER ModelSrcPath
    Path where extracted model will be saved.

.PARAMETER OutputBimFile
    Optional path to copy the extracted BIM file.

.PARAMETER SkipDotNetInstall
    Skip automatic .NET runtime installation.

.PARAMETER CleanupTemp
    Remove temporary files after extraction.

.EXAMPLE
    .\Extract-PbixWithPbiTools.ps1 -SourcePath ".\Reports" -ModelSrcPath ".\ModelSrc"

.EXAMPLE
    .\Extract-PbixWithPbiTools.ps1 -SourcePath ".\Reports" -ModelSrcPath ".\ModelSrc" -OutputBimFile ".\artifacts\model.bim"

.NOTES
    Author: D8A AI XYZ LTD
    Version: 2.1 (Refactored with modular functions)
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,

    [Parameter(Mandatory = $true)]
    [string]$ModelSrcPath,

    [Parameter(Mandatory = $false)]
    [string]$OutputBimFile,

    [Parameter(Mandatory = $false)]
    [switch]$SkipDotNetInstall,

    [Parameter(Mandatory = $false)]
    [switch]$CleanupTemp
)

$ErrorActionPreference = 'Stop'
$startTime = Get-Date

#region Helper Functions

function Get-SafePathString {
    <#
    .SYNOPSIS
        Safely converts various path types to a string.
    #>
    param($InputPath)
    
    if ($null -eq $InputPath) { return $null }
    
    # If it's already a string, return it
    if ($InputPath -is [string]) { 
        if ([string]::IsNullOrWhiteSpace($InputPath)) { return $null }
        return $InputPath 
    }
    
    # If it's a PathInfo object (from Get-Location), get the Path property
    if ($InputPath.PSObject.Properties['Path'] -and $InputPath.Path -is [string]) { 
        return $InputPath.Path 
    }
    
    # If it's an array, take the first element
    if ($InputPath -is [array] -and $InputPath.Count -gt 0) {
        return Get-SafePathString $InputPath[0]
    }
    
    # Try ToString as last resort
    try {
        $str = $InputPath.ToString()
        if ($str -and $str -ne $InputPath.GetType().FullName) {
            return $str
        }
    } catch {}
    
    return $null
}

function Join-PathSafe {
    <#
    .SYNOPSIS
        Safely joins paths, handling null/empty values and type conversion.
    #>
    param(
        [Parameter(Mandatory = $true)]
        $BasePath,
        
        [Parameter(Mandatory = $true)]
        [string]$ChildPath
    )
    
    $baseString = Get-SafePathString $BasePath
    
    if ([string]::IsNullOrWhiteSpace($baseString)) {
        return $null
    }
    
    try {
        return Join-Path -Path $baseString -ChildPath $ChildPath
    } catch {
        Write-PipelineMessage "Join-PathSafe failed for base '$baseString' and child '$ChildPath': $($_.Exception.Message)" -Type Debug
        return $null
    }
}

function Write-PipelineMessage {
    <#
    .SYNOPSIS
        Writes messages with Azure DevOps formatting support.
    #>
    param(
        [string]$Message,
        [ValidateSet('Info', 'Warning', 'Error', 'Success', 'Section', 'Debug')]
        [string]$Type = 'Info'
    )
    
    switch ($Type) {
        'Info'    { Write-Host $Message -ForegroundColor Gray }
        'Warning' { 
            Write-Host "[WARNING] $Message" -ForegroundColor Yellow
            if ($env:TF_BUILD) { Write-Host "##vso[task.logissue type=warning]$Message" }
        }
        'Error'   { 
            Write-Host "[ERROR] $Message" -ForegroundColor Red
            if ($env:TF_BUILD) { Write-Host "##vso[task.logissue type=error]$Message" }
        }
        'Success' { Write-Host "[OK] $Message" -ForegroundColor Green }
        'Section' { 
            Write-Host ""
            Write-Host $Message -ForegroundColor Cyan
            if ($env:TF_BUILD) { Write-Host "##[section]$Message" }
        }
        'Debug'   { Write-Host "[DEBUG] $Message" -ForegroundColor DarkGray }
    }
}

function Invoke-WebRequestWithRetry {
    <#
    .SYNOPSIS
        Downloads a file with retry logic and timeout.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,
        
        [Parameter(Mandatory = $true)]
        [string]$OutFile,
        
        [int]$MaxRetries = 3,
        [int]$RetryDelaySeconds = 5,
        [int]$TimeoutSec = 120
    )
    
    $attempt = 0
    $lastError = $null
    
    while ($attempt -lt $MaxRetries) {
        $attempt++
        try {
            Write-PipelineMessage "Download attempt $attempt of $MaxRetries from: $Uri" -Type Info
            Invoke-WebRequest -Uri $Uri -OutFile $OutFile -UseBasicParsing -TimeoutSec $TimeoutSec -ErrorAction Stop
            return $true
        } catch {
            $lastError = $_
            Write-PipelineMessage "Attempt $attempt failed: $($_.Exception.Message)" -Type Warning
            if ($attempt -lt $MaxRetries) {
                Write-PipelineMessage "Retrying in $RetryDelaySeconds seconds..." -Type Info
                Start-Sleep -Seconds $RetryDelaySeconds
            }
        }
    }
    
    throw "Download failed after $MaxRetries attempts. Last error: $($lastError.Exception.Message)"
}

function Test-PowerBIDesktopInstalled {
    <#
    .SYNOPSIS
        Checks if Power BI Desktop is installed on the system.
    #>
    $pbiPaths = @(
        "${env:ProgramFiles}\Microsoft Power BI Desktop\bin\PBIDesktop.exe",
        "${env:ProgramFiles(x86)}\Microsoft Power BI Desktop\bin\PBIDesktop.exe",
        "$env:LOCALAPPDATA\Microsoft\WindowsApps\PBIDesktop.exe"
    )
    
    foreach ($path in $pbiPaths) {
        if (Test-Path $path) {
            return @{ Installed = $true; Path = $path }
        }
    }
    
    return @{ Installed = $false; Path = $null }
}

function Test-PbixFile {
    <#
    .SYNOPSIS
        Validates that a PBIX file exists and appears to be valid.
    #>
    param([string]$Path)
    
    # Check file exists
    if (-not (Test-Path $Path)) {
        return @{ Valid = $false; Reason = "File not found: $Path" }
    }
    
    # Check file has content
    $fileInfo = Get-Item $Path
    if ($fileInfo.Length -eq 0) {
        return @{ Valid = $false; Reason = "File is empty (0 bytes)" }
    }
    
    # Check if it's a valid ZIP archive (PBIX is ZIP-based)
    try {
        $zipStream = [System.IO.File]::OpenRead($Path)
        $buffer = New-Object byte[] 4
        $bytesRead = $zipStream.Read($buffer, 0, 4)
        $zipStream.Close()
        
        if ($bytesRead -lt 4) {
            return @{ Valid = $false; Reason = "File too small to be a valid PBIX" }
        }
        
        # ZIP magic number: PK (0x50 0x4B)
        if ($buffer[0] -ne 0x50 -or $buffer[1] -ne 0x4B) {
            return @{ Valid = $false; Reason = "Not a valid PBIX/ZIP file (invalid header)" }
        }
    } catch {
        return @{ Valid = $false; Reason = "Cannot read file: $($_.Exception.Message)" }
    }
    
    return @{ Valid = $true; Reason = "OK"; Size = $fileInfo.Length }
}

function Get-ToolListPaths {
    <#
    .SYNOPSIS
        Builds a list of possible ToolList folder paths to search.
    #>
    param([string]$ScriptPath)
    
    $paths = @()
    
    # Primary: BUILD_SOURCESDIRECTORY (most reliable in Azure DevOps)
    if ($env:BUILD_SOURCESDIRECTORY) {
        $p = Join-PathSafe $env:BUILD_SOURCESDIRECTORY "BI_Platform_Project\SharedResource\ToolList"
        if ($p) { $paths += $p }
    }
    
    # From current working directory
    $pwdString = Get-SafePathString $PWD
    if ($pwdString) {
        $p = Join-PathSafe $pwdString "BI_Platform_Project\SharedResource\ToolList"
        if ($p) { $paths += $p }
    }
    
    # From current location (Get-Location)
    try {
        $currentLoc = Get-SafePathString (Get-Location)
        if ($currentLoc -and $currentLoc -ne $pwdString) {
            $p = Join-PathSafe $currentLoc "BI_Platform_Project\SharedResource\ToolList"
            if ($p) { $paths += $p }
        }
    } catch {}
    
    # Relative to script location
    if ($ScriptPath) {
        $scriptParent = Split-Path $ScriptPath -Parent -ErrorAction SilentlyContinue
        if ($scriptParent) {
            $p1 = Join-PathSafe $scriptParent "ToolList"
            $p2 = Join-PathSafe $scriptParent "..\ToolList"
            $p3 = Join-PathSafe $scriptParent "..\..\SharedResource\ToolList"
            if ($p1) { $paths += $p1 }
            if ($p2) { $paths += $p2 }
            if ($p3) { $paths += $p3 }
        }
    }
    
    # Remove nulls and duplicates
    return $paths | Where-Object { $_ } | Select-Object -Unique
}

function Find-ToolInPath {
    <#
    .SYNOPSIS
        Searches for a tool executable in given paths, extracting ZIPs if needed.
    #>
    param(
        [string[]]$SearchPaths,
        [string]$ToolNamePattern,
        [string]$PreferredExeName,
        [string]$ZipPattern
    )
    
    foreach ($searchPath in $SearchPaths) {
        if (-not (Test-Path $searchPath -ErrorAction SilentlyContinue)) {
            continue
        }
        
        $resolvedPath = $null
        try {
            $resolvedPathObj = Resolve-Path $searchPath -ErrorAction Stop
            $resolvedPath = Get-SafePathString $resolvedPathObj
        } catch {
            continue
        }
        
        Write-PipelineMessage "Checking: $resolvedPath" -Type Debug
        
        # Check for ZIP files and extract them if needed
        if ($ZipPattern) {
            $zipFiles = Get-ChildItem -Path $resolvedPath -Filter "*.zip" -ErrorAction SilentlyContinue | 
                Where-Object { $_.Name -like $ZipPattern }
            
            foreach ($zipFile in $zipFiles) {
                $extractPath = $null
                
                # Try to extract to ToolList folder first
                try {
                    $testFile = Join-Path $resolvedPath ".write-test-$(Get-Random)"
                    "test" | Out-File -FilePath $testFile -ErrorAction Stop
                    Remove-Item $testFile -ErrorAction Stop
                    $extractPath = Join-Path $resolvedPath $zipFile.BaseName
                } catch {
                    # Not writable, use temp location
                    $extractPath = Join-Path $env:TEMP "ToolList\$($zipFile.BaseName)"
                    Write-PipelineMessage "ToolList not writable, using temp: $extractPath" -Type Debug
                }
                
                if (-not (Test-Path $extractPath)) {
                    Write-PipelineMessage "Extracting $($zipFile.Name)..." -Type Info
                    try {
                        $parentDir = Split-Path $extractPath -Parent
                        if (-not (Test-Path $parentDir)) {
                            New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
                        }
                        Expand-Archive -Path $zipFile.FullName -DestinationPath $extractPath -Force -ErrorAction Stop
                        Write-PipelineMessage "Extracted $($zipFile.Name)" -Type Success
                    } catch {
                        Write-PipelineMessage "Failed to extract $($zipFile.Name): $($_.Exception.Message)" -Type Warning
                    }
                }
            }
        }
        
        # Look for the executable
        $allExes = Get-ChildItem -Path $resolvedPath -Filter "*.exe" -Recurse -ErrorAction SilentlyContinue | 
            Where-Object { $_.Name -like $ToolNamePattern }
        
        if ($allExes) {
            Write-PipelineMessage "Found $($allExes.Count) executable(s) matching pattern '$ToolNamePattern': $($allExes.Name -join ', ')" -Type Debug
            # Prefer specific exe name if provided
            $foundExe = $null
            if ($PreferredExeName) {
                $foundExe = $allExes | Where-Object { $_.Name -eq $PreferredExeName } | Select-Object -First 1
                
                # If preferred not found, exclude .core versions (they don't support extract command)
                if (-not $foundExe) {
                    $nonCoreExes = $allExes | Where-Object { $_.Name -notlike "*.core.*" }
                    if ($nonCoreExes) {
                        $foundExe = $nonCoreExes | Select-Object -First 1
                        Write-PipelineMessage "Preferred '$PreferredExeName' not found, using non-core version: $($foundExe.Name)" -Type Warning
                    } else {
                        Write-PipelineMessage "Only .core version found, which doesn't support 'extract' command. Skipping..." -Type Warning
                    }
                }
            } else {
                # No preference specified, take first match
                $foundExe = $allExes | Select-Object -First 1
            }
            
            if ($foundExe) {
                return $foundExe.FullName
            }
        }
    }
    
    return $null
}

function Write-ExtractionSummary {
    <#
    .SYNOPSIS
        Outputs a summary of the extraction process.
    #>
    param(
        [bool]$Success,
        [string]$Method,
        [string]$ToolSource,
        [string]$PbixFile,
        [string]$OutputPath,
        [int]$FileCount,
        [TimeSpan]$Duration
    )
    
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "EXTRACTION SUMMARY" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    
    $statusColor = if ($Success) { 'Green' } else { 'Red' }
    $statusText = if ($Success) { 'SUCCESS' } else { 'FAILED' }
    
    Write-Host "Status:           $statusText" -ForegroundColor $statusColor
    Write-Host "Source File:      $PbixFile" -ForegroundColor Gray
    Write-Host "Output Path:      $OutputPath" -ForegroundColor Gray
    Write-Host "Files Extracted:  $FileCount" -ForegroundColor Gray
    Write-Host "Tool Source:      $ToolSource" -ForegroundColor Gray
    Write-Host "Method:           $Method" -ForegroundColor Gray
    Write-Host "Duration:         $($Duration.TotalSeconds.ToString('F1')) seconds" -ForegroundColor Gray
    Write-Host "========================================" -ForegroundColor Cyan
}

#endregion

#region Main Script

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Extracting Semantic Model for Version Control" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

# Find PBIX file
$pbixFile = Get-ChildItem -Path $SourcePath -Filter "*.pbix" -ErrorAction SilentlyContinue | Select-Object -First 1

if (-not $pbixFile) {
    Write-PipelineMessage "No PBIX file found in $SourcePath - skipping extraction" -Type Warning
    Write-Host "##vso[task.setvariable variable=HasModelSrc]false"
    exit 0
}

# Validate PBIX file
Write-Host "Validating PBIX file..." -ForegroundColor Gray
$validation = Test-PbixFile -Path $pbixFile.FullName
if (-not $validation.Valid) {
    Write-PipelineMessage "Invalid PBIX file: $($validation.Reason)" -Type Error
    Write-Host "##vso[task.setvariable variable=HasModelSrc]false"
    exit 1
}

Write-Host "PBIX File: $($pbixFile.FullName)" -ForegroundColor Yellow
Write-Host "ModelSrc Path: $ModelSrcPath" -ForegroundColor Yellow
Write-PipelineMessage "PBIX file validation passed (Size: $([math]::Round($validation.Size / 1MB, 2)) MB)" -Type Success

# Determine script location
$scriptLocation = $PSScriptRoot
if (-not $scriptLocation) {
    $scriptLocation = Split-Path -Parent $MyInvocation.MyCommand.Path -ErrorAction SilentlyContinue
}

# Initialize tracking variables
$pbiToolsCommand = $null
$useDotNetTool = $false
$useRepositoryTool = $false
$useDownloadedTool = $false
$extractionSuccess = $false
$extractionMethod = ""

# Step 0: Check/Install .NET Runtime (unless skipped)
if (-not $SkipDotNetInstall) {
    Write-PipelineMessage "Step 0: Checking .NET Runtime..." -Type Section

    $dotnetVersion = $null
    try {
        $dotnetVersion = & dotnet --version 2>$null
        Write-PipelineMessage "Found .NET version: $dotnetVersion" -Type Info
    } catch {
        Write-PipelineMessage ".NET not found in PATH" -Type Warning
    }

    # Check if .NET 8+ runtime is available
    $hasNet8 = $false
    try {
        $runtimes = & dotnet --list-runtimes 2>$null
        if ($runtimes -match "Microsoft\.NETCore\.App [89]\.") {
            $hasNet8 = $true
            Write-PipelineMessage ".NET 8+ runtime available" -Type Success
        }
    } catch {}

    if (-not $hasNet8) {
        Write-PipelineMessage "Installing .NET 8 Runtime..." -Type Info
        
        try {
            $dotnetInstallerUrl = "https://dot.net/v1/dotnet-install.ps1"
            $dotnetInstallScript = "$env:TEMP\dotnet-install.ps1"
            
            Invoke-WebRequestWithRetry -Uri $dotnetInstallerUrl -OutFile $dotnetInstallScript -MaxRetries 2 -TimeoutSec 60
            & $dotnetInstallScript -Channel 8.0 -Runtime dotnet -InstallDir "$env:LOCALAPPDATA\Microsoft\dotnet" 2>&1 | Out-Null
            
            # Add to PATH for this session
            $env:PATH = "$env:LOCALAPPDATA\Microsoft\dotnet;$env:PATH"
            Write-PipelineMessage ".NET 8 Runtime installed" -Type Success
        } catch {
            Write-PipelineMessage "Failed to install .NET 8: $($_.Exception.Message)" -Type Warning
            Write-PipelineMessage "Continuing with existing runtime..." -Type Info
        }
    }
} else {
    Write-PipelineMessage "Skipping .NET installation (SkipDotNetInstall flag set)" -Type Info
}

# Step 0.5: Check for pbi-tools in ToolList folder (repository)
Write-PipelineMessage "Step 0.5: Checking for pbi-tools in repository ToolList folder..." -Type Section

$toolListPaths = Get-ToolListPaths -ScriptPath $scriptLocation
Write-PipelineMessage "Searching in $($toolListPaths.Count) possible ToolList locations" -Type Info

$pbiToolsCommand = Find-ToolInPath -SearchPaths $toolListPaths `
    -ToolNamePattern "*pbi-tools*" `
    -PreferredExeName "pbi-tools.exe" `
    -ZipPattern "*pbi-tools*"

if ($pbiToolsCommand) {
    $useRepositoryTool = $true
    Write-PipelineMessage "Found pbi-tools in repository: $pbiToolsCommand" -Type Success
    Write-PipelineMessage "Using repository version - skipping download/installation" -Type Info
}

# Step 1: Try installing pbi-tools as .NET tool (if not found in repository)
if (-not $useRepositoryTool) {
    Write-PipelineMessage "Step 1: Attempting to install pbi-tools as .NET tool..." -Type Section

    try {
        # Check if pbi-tools is already installed
        $pbiToolsInstalled = $false
        try {
            $toolList = & dotnet tool list --global 2>$null
            if ($toolList -match "pbi-tools") {
                $pbiToolsInstalled = $true
                Write-PipelineMessage "pbi-tools already installed as .NET tool" -Type Success
            }
        } catch {}

        if (-not $pbiToolsInstalled) {
            Write-PipelineMessage "Installing pbi-tools globally as .NET tool..." -Type Info
            $packageNames = @("pbi-tools")
            $installSuccess = $false
            
            foreach ($packageName in $packageNames) {
                try {
                    Write-PipelineMessage "Trying package: $packageName" -Type Debug
                    & dotnet tool install --global $packageName 2>&1 | Out-Null
                    
                    if ($LASTEXITCODE -eq 0) {
                        $installSuccess = $true
                        Write-PipelineMessage "$packageName installed as .NET tool" -Type Success
                        break
                    }
                } catch {
                    Write-PipelineMessage "Failed to install ${packageName}: $($_.Exception.Message)" -Type Warning
                    continue
                }
            }
            
            if (-not $installSuccess) {
                throw "Failed to install pbi-tools as .NET tool"
            }
        }

        # Verify pbi-tools is accessible
        $testCommand = & pbi-tools info 2>&1
        if ($LASTEXITCODE -eq 0 -or $testCommand) {
            $pbiToolsCommand = "pbi-tools"
            $useDotNetTool = $true
            Write-PipelineMessage "Using pbi-tools .NET tool" -Type Success
        } else {
            throw "pbi-tools command not accessible after installation"
        }
    } catch {
        Write-PipelineMessage "Option 1 failed: $($_.Exception.Message)" -Type Warning
        Write-PipelineMessage "Falling back to standalone download..." -Type Info
        $useDotNetTool = $false
    }
}

# Step 2: Download standalone pbi-tools (if previous methods failed)
if (-not $useRepositoryTool -and -not $useDotNetTool) {
    Write-PipelineMessage "Step 2: Downloading standalone pbi-tools..." -Type Section

    $pbiToolsPath = "$env:TEMP\pbi-tools"
    $pbiToolsZip = "$env:TEMP\pbi-tools.zip"

    # Check for existing installation
    $pbiToolsExe = Get-ChildItem -Path $pbiToolsPath -Filter "pbi-tools.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1

    if (-not $pbiToolsExe) {
        $downloadSuccess = $false
        
        # Try GitHub API to find latest release
        try {
            Write-PipelineMessage "Querying GitHub API for latest pbi-tools release..." -Type Info
            $apiUrl = "https://api.github.com/repos/pbi-tools/pbi-tools/releases/latest"
            $releaseInfo = Invoke-RestMethod -Uri $apiUrl -UseBasicParsing -TimeoutSec 30 -ErrorAction Stop
            
            $winAsset = $releaseInfo.assets | Where-Object { 
                $_.name -like "*win-x64*" -or ($_.name -like "*.zip" -and $_.name -notlike "*core*")
            } | Select-Object -First 1
            
            if ($winAsset) {
                Write-PipelineMessage "Found release: $($winAsset.name)" -Type Info
                
                Invoke-WebRequestWithRetry -Uri $winAsset.browser_download_url -OutFile $pbiToolsZip -MaxRetries 3 -TimeoutSec 120
                
                if (Test-Path $pbiToolsPath) {
                    Remove-Item -Path $pbiToolsPath -Recurse -Force
                }
                New-Item -ItemType Directory -Path $pbiToolsPath -Force | Out-Null
                Expand-Archive -Path $pbiToolsZip -DestinationPath $pbiToolsPath -Force
                
                # Find the exe - prefer pbi-tools.exe over pbi-tools.core.exe
                $allExes = Get-ChildItem -Path $pbiToolsPath -Filter "*.exe" -Recurse -ErrorAction SilentlyContinue | 
                    Where-Object { $_.Name -like "*pbi-tools*" }
                
                $pbiToolsExe = $allExes | Where-Object { $_.Name -eq "pbi-tools.exe" } | Select-Object -First 1
                if (-not $pbiToolsExe) {
                    $pbiToolsExe = $allExes | Select-Object -First 1
                }
                
                if ($pbiToolsExe) {
                    $downloadSuccess = $true
                    Write-PipelineMessage "pbi-tools downloaded successfully" -Type Success
                }
            }
        } catch {
            Write-PipelineMessage "GitHub API query failed: $($_.Exception.Message)" -Type Warning
        }
        
        # Fallback: Try direct download with known versions
        if (-not $downloadSuccess) {
            $releaseVersions = @("1.2.0", "1.1.0", "1.0.0")
            
            foreach ($version in $releaseVersions) {
                $urlPatterns = @(
                    "https://github.com/pbi-tools/pbi-tools/releases/download/$version/pbi-tools.$version`_win-x64.zip",
                    "https://github.com/pbi-tools/pbi-tools/releases/download/v$version/pbi-tools.$version`_win-x64.zip"
                )
                
                foreach ($releaseUrl in $urlPatterns) {
                    try {
                        Invoke-WebRequestWithRetry -Uri $releaseUrl -OutFile $pbiToolsZip -MaxRetries 2 -TimeoutSec 120
                        
                        if (Test-Path $pbiToolsPath) {
                            Remove-Item -Path $pbiToolsPath -Recurse -Force
                        }
                        New-Item -ItemType Directory -Path $pbiToolsPath -Force | Out-Null
                        Expand-Archive -Path $pbiToolsZip -DestinationPath $pbiToolsPath -Force
                        
                        $allExes = Get-ChildItem -Path $pbiToolsPath -Filter "*.exe" -Recurse -ErrorAction SilentlyContinue | 
                            Where-Object { $_.Name -like "*pbi-tools*" }
                        
                        $pbiToolsExe = $allExes | Where-Object { $_.Name -eq "pbi-tools.exe" } | Select-Object -First 1
                        if (-not $pbiToolsExe) {
                            $pbiToolsExe = $allExes | Select-Object -First 1
                        }
                        
                        if ($pbiToolsExe) {
                            $downloadSuccess = $true
                            Write-PipelineMessage "pbi-tools v$version downloaded successfully" -Type Success
                            break
                        }
                    } catch {
                        Write-PipelineMessage "Failed to download from $releaseUrl" -Type Debug
                        continue
                    }
                }
                
                if ($downloadSuccess) { break }
            }
        }

        if (-not $downloadSuccess -or -not $pbiToolsExe) {
            Write-PipelineMessage "Could not download pbi-tools" -Type Warning
        }
    } else {
        Write-PipelineMessage "Using existing pbi-tools at: $($pbiToolsExe.FullName)" -Type Success
    }

    if ($pbiToolsExe) {
        $pbiToolsCommand = $pbiToolsExe.FullName
        $useDownloadedTool = $true
        
        # Warn if we only found .core version
        if ($pbiToolsExe.Name -eq "pbi-tools.core.exe") {
            Write-PipelineMessage "Found pbi-tools.core.exe which may not support 'extract' command" -Type Warning
        }
    }
}

# Step 3: Extract PBIX using pbi-tools
Write-PipelineMessage "Step 3: Extracting PBIX to BIM..." -Type Section

# Create/clean ModelSrc folder
if (Test-Path $ModelSrcPath) {
    Remove-Item -Path $ModelSrcPath -Recurse -Force
}
New-Item -ItemType Directory -Path $ModelSrcPath -Force | Out-Null

# Try pbi-tools extraction
if ($pbiToolsCommand) {
    # Check if Power BI Desktop is installed (required for pbi-tools extract)
    $pbiCheck = Test-PowerBIDesktopInstalled
    if (-not $pbiCheck.Installed) {
        Write-PipelineMessage "Power BI Desktop is not installed on this system" -Type Warning
        Write-PipelineMessage "pbi-tools requires Power BI Desktop to extract PBIX files" -Type Warning
        Write-PipelineMessage "Power BI Desktop DLLs are needed to read PBIX file format" -Type Warning
        Write-PipelineMessage "Skipping pbi-tools extraction, trying fallback methods..." -Type Info
        # Skip pbi-tools extraction entirely - it will fail without Power BI Desktop
    } else {
        Write-PipelineMessage "Attempting extraction with pbi-tools..." -Type Info
        Write-PipelineMessage "Tool: $pbiToolsCommand" -Type Debug
        Write-PipelineMessage "Power BI Desktop found at: $($pbiCheck.Path)" -Type Debug
        
        try {
        # Step 3.1: Extract PBIX contents
        Write-PipelineMessage "Step 3.1: Extracting PBIX contents..." -Type Info
        $extractCmd = "$pbiToolsCommand extract `"$($pbixFile.FullName)`" -extractFolder `"$ModelSrcPath`" -modelSerialization Raw"
        Write-PipelineMessage "Command: $extractCmd" -Type Debug
        
        $extractOutput = & $pbiToolsCommand extract "$($pbixFile.FullName)" -extractFolder "$ModelSrcPath" -modelSerialization Raw 2>&1 | ForEach-Object { 
            Write-Host $_ -ForegroundColor Gray
            $_
        }
        
        $exitCode = $LASTEXITCODE
        $outputText = $extractOutput -join "`n"
        Write-PipelineMessage "pbi-tools extract exit code: $exitCode" -Type Debug

        if ($exitCode -ne 0) {
            # Check for specific Power BI Desktop error
            if ($outputText -match "No.*Power BI Desktop.*found" -or $outputText -match "Microsoft.PowerBI.Packaging") {
                Write-PipelineMessage "pbi-tools requires Power BI Desktop to be installed" -Type Error
                Write-PipelineMessage "Power BI Desktop DLLs are needed to read PBIX file format" -Type Error
                Write-PipelineMessage "This is a limitation of pbi-tools - it cannot extract PBIX without Power BI Desktop" -Type Error
                throw "Power BI Desktop not installed (required for pbi-tools extract)"
            }
            throw "pbi-tools extract failed with exit code $exitCode"
        }
        
        # Check for thin report (no embedded model)
        $modelFolder = Join-Path $ModelSrcPath "Model"
        $databaseJson = Join-Path $modelFolder "database.json"
        
        if (-not (Test-Path $databaseJson)) {
            Write-PipelineMessage "No embedded model found - this may be a thin report" -Type Warning
            Write-PipelineMessage "Thin reports connect to external datasets and don't contain embedded models" -Type Info
            throw "No embedded model to extract (thin report detected)"
        }
        
        Write-PipelineMessage "PBIX extracted successfully" -Type Success
        
        # Step 3.2: Generate BIM file
        Write-PipelineMessage "Step 3.2: Generating BIM file..." -Type Info
        & $pbiToolsCommand generate-bim "$ModelSrcPath" 2>&1 | ForEach-Object { 
            Write-Host $_ -ForegroundColor Gray 
        }
        
        $generateExitCode = $LASTEXITCODE
        Write-PipelineMessage "pbi-tools generate-bim exit code: $generateExitCode" -Type Debug
        
        if ($generateExitCode -ne 0) {
            throw "pbi-tools generate-bim failed with exit code $generateExitCode"
        }
        
        # Verify BIM file was created
        $bimFile = Get-ChildItem -Path $ModelSrcPath -Filter "*.bim" -ErrorAction SilentlyContinue | Select-Object -First 1
        
        if (-not $bimFile) {
            throw "BIM file not found after generate-bim command"
        }
        
        Write-PipelineMessage "BIM file generated: $($bimFile.FullName)" -Type Success
        
        # Validate BIM file
        try {
            $bimContent = Get-Content $bimFile.FullName -Raw -ErrorAction Stop
            $bimJson = $bimContent | ConvertFrom-Json -ErrorAction Stop
            
            $tableCount = if ($bimJson.model.tables) { $bimJson.model.tables.Count } else { 0 }
            Write-PipelineMessage "BIM validation passed - contains $tableCount table(s)" -Type Success
        } catch {
            Write-PipelineMessage "BIM file validation warning: $($_.Exception.Message)" -Type Warning
        }
        
            $extractionSuccess = $true
            $extractionMethod = "pbi-tools (extract + generate-bim)"
            
        } catch {
            Write-PipelineMessage "pbi-tools extraction failed: $($_.Exception.Message)" -Type Warning
        }
    }
}

# Step 3.5: Try Tabular Editor as fallback
if (-not $extractionSuccess) {
    Write-PipelineMessage "Step 3.5: Attempting Tabular Editor fallback..." -Type Section
    
    $tabularEditorCommand = Find-ToolInPath -SearchPaths $toolListPaths `
        -ToolNamePattern "TabularEditor*.exe" `
        -PreferredExeName "TabularEditor.exe" `
        -ZipPattern "*TabularEditor*"
    
    # Download if not found
    if (-not $tabularEditorCommand) {
        Write-PipelineMessage "Tabular Editor not found in ToolList, attempting download..." -Type Info
        try {
            $tePath = "$env:TEMP\TabularEditor"
            $teZip = "$env:TEMP\TabularEditor.zip"
            
            $teApiUrl = "https://api.github.com/repos/TabularEditor/TabularEditor/releases/latest"
            $teReleaseInfo = Invoke-RestMethod -Uri $teApiUrl -UseBasicParsing -TimeoutSec 30 -ErrorAction Stop
            $teAsset = $teReleaseInfo.assets | Where-Object { $_.name -like "*Portable*" } | Select-Object -First 1
            
            if ($teAsset) {
                Invoke-WebRequestWithRetry -Uri $teAsset.browser_download_url -OutFile $teZip -MaxRetries 2 -TimeoutSec 120
                
                if (Test-Path $tePath) {
                    Remove-Item -Path $tePath -Recurse -Force
                }
                New-Item -ItemType Directory -Path $tePath -Force | Out-Null
                Expand-Archive -Path $teZip -DestinationPath $tePath -Force
                
                $teExe = Get-ChildItem -Path $tePath -Filter "TabularEditor*.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($teExe) {
                    $tabularEditorCommand = $teExe.FullName
                    Write-PipelineMessage "Tabular Editor downloaded" -Type Success
                }
            }
        } catch {
            Write-PipelineMessage "Failed to download Tabular Editor: $($_.Exception.Message)" -Type Warning
        }
    }
    
    if ($tabularEditorCommand) {
        try {
            $bimOutputPath = Join-Path $ModelSrcPath "model.bim"
            Write-PipelineMessage "Running Tabular Editor extraction..." -Type Info
            & $tabularEditorCommand "$($pbixFile.FullName)" -B "$bimOutputPath" 2>&1 | ForEach-Object { 
                Write-Host $_ -ForegroundColor Gray 
            }
            
            if (Test-Path $bimOutputPath) {
                $extractionSuccess = $true
                $extractionMethod = "Tabular Editor"
                Write-PipelineMessage "Tabular Editor extraction successful" -Type Success
            } else {
                throw "BIM file not created by Tabular Editor"
            }
        } catch {
            Write-PipelineMessage "Tabular Editor extraction failed: $($_.Exception.Message)" -Type Warning
        }
    }
}

# Step 4: Power BI Premium Workspace method (requires Premium capacity)
if (-not $extractionSuccess) {
    Write-PipelineMessage "Step 4: Attempting Power BI Premium Workspace method..." -Type Section
    
    # Check if Premium credentials are available
    # Support multiple naming conventions:
    # - New: PBI_TENANT_ID, PBI_CLIENT_ID, PBI_CLIENT_SECRET, PBI_WORKSPACE_ID
    # - Existing: TenantId, ServicePrincipalClientId, ServicePrincipalSecret (from variable group)
    # - Variable Group: pbi-svc-user-password (Azure DevOps converts hyphens to underscores in env vars)
    # Use proper fallback logic (PowerShell -or doesn't work for variable assignment)
    $tenantId = if ($env:PBI_TENANT_ID) { $env:PBI_TENANT_ID } elseif ($env:TenantId) { $env:TenantId } else { $null }
    $clientId = if ($env:PBI_CLIENT_ID) { $env:PBI_CLIENT_ID } elseif ($env:ServicePrincipalClientId) { $env:ServicePrincipalClientId } else { $null }
    # Check multiple secret variable names
    # Azure DevOps converts Key Vault secret names to environment variables by:
    # 1. Converting to UPPERCASE
    # 2. Preserving hyphens (NOT converting to underscores for Key Vault secrets)
    # So "pbi-svc-user-password" becomes "PBI-SVC-USER-PASSWORD"
    # Note: Variable group variables may use underscores, but Key Vault secrets use hyphens
    # First try direct access for common formats
    $clientSecret = if ($env:PBI_CLIENT_SECRET) { $env:PBI_CLIENT_SECRET } 
                    elseif ($env:ServicePrincipalSecret) { $env:ServicePrincipalSecret }
                    else {
                        # Try accessing via Get-ChildItem to handle hyphens in variable names
                        # Key Vault secrets preserve hyphens: "pbi-svc-user-password" -> "PBI-SVC-USER-PASSWORD"
                        $secretVar = Get-ChildItem Env: | Where-Object { 
                            $_.Name -eq 'PBI-SVC-USER-PASSWORD' -or
                            $_.Name -eq 'PBI_SVC_USER_PASSWORD' -or
                            $_.Name -eq 'pbi-svc-user-password' -or 
                            $_.Name -eq 'pbi_svc_user_password' -or
                            ($_.Name -like '*pbi*svc*user*password*' -and 
                             $_.Name -notlike '*email*' -and $_.Name -notlike '*EMAIL*' -and
                             $_.Name -notlike '*subscription*' -and $_.Name -notlike '*SUBSCRIPTION*')
                        } | Select-Object -First 1
                        if ($secretVar) { $secretVar.Value } else { $null }
                    }
    $workspaceId = $env:PBI_WORKSPACE_ID  # Optional - will create workspace if not provided
    
    # Debug: Log which variables are available (without exposing secrets)
    Write-PipelineMessage "Checking Premium credentials..." -Type Debug
    Write-PipelineMessage "PBI_TENANT_ID: $(if ($env:PBI_TENANT_ID) { 'Set' } else { 'Not Set' })" -Type Debug
    Write-PipelineMessage "TenantId: $(if ($env:TenantId) { 'Set' } else { 'Not Set' })" -Type Debug
    Write-PipelineMessage "PBI_CLIENT_ID: $(if ($env:PBI_CLIENT_ID) { 'Set' } else { 'Not Set' })" -Type Debug
    Write-PipelineMessage "ServicePrincipalClientId: $(if ($env:ServicePrincipalClientId) { 'Set' } else { 'Not Set' })" -Type Debug
    Write-PipelineMessage "PBI_CLIENT_SECRET: $(if ($env:PBI_CLIENT_SECRET) { 'Set' } else { 'Not Set' })" -Type Debug
    Write-PipelineMessage "ServicePrincipalSecret: $(if ($env:ServicePrincipalSecret) { 'Set' } else { 'Not Set' })" -Type Debug
    # Check for hyphenated format (Key Vault secrets preserve hyphens)
    $hyphenatedCheck = (Get-ChildItem Env: | Where-Object { $_.Name -eq 'PBI-SVC-USER-PASSWORD' } | Select-Object -First 1)
    Write-PipelineMessage "PBI-SVC-USER-PASSWORD: $(if ($hyphenatedCheck) { 'Set' } else { 'Not Set' })" -Type Debug
    Write-PipelineMessage "PBI_SVC_USER_PASSWORD: $(if ($env:PBI_SVC_USER_PASSWORD) { 'Set' } else { 'Not Set' })" -Type Debug
    # Search for any variable containing pbi/svc/user/password (excluding email and subscription)
    $secretVarCheck = Get-ChildItem Env: | Where-Object { 
        ($_.Name -like '*pbi*svc*user*password*' -or $_.Name -like '*PBI*SVC*USER*PASSWORD*') -and
        $_.Name -notlike '*email*' -and $_.Name -notlike '*EMAIL*' -and
        $_.Name -notlike '*subscription*' -and $_.Name -notlike '*SUBSCRIPTION*'
    } | Select-Object -First 1
    $secretStatus = if ($secretVarCheck) { "Set (found as: $($secretVarCheck.Name))" } else { 'Not Set' }
    Write-PipelineMessage "pbi-svc-user-password (searched): $secretStatus" -Type Debug
    # Debug: List all environment variables containing "pbi" or "svc" to help diagnose
    $allPbiVars = Get-ChildItem Env: | Where-Object { 
        $_.Name -like '*pbi*' -or $_.Name -like '*PBI*' -or 
        $_.Name -like '*svc*' -or $_.Name -like '*SVC*' 
    } | Select-Object Name, @{Name='HasValue';Expression={if($_.Value -and $_.Value.Length -gt 0){'Set'}else{'Empty'}}}
    if ($allPbiVars) {
        Write-PipelineMessage "All environment variables containing 'pbi' or 'svc':" -Type Debug
        foreach ($var in $allPbiVars) {
            Write-PipelineMessage "  - $($var.Name): $($var.HasValue)" -Type Debug
        }
    } else {
        Write-PipelineMessage "No environment variables found containing 'pbi' or 'svc'" -Type Debug
    }
    Write-PipelineMessage "PBI_WORKSPACE_ID: $(if ($env:PBI_WORKSPACE_ID) { 'Set' } else { 'Not Set' })" -Type Debug
    
    # Get Premium Capacity ID from config if available
    $premiumCapacityId = $null
    try {
        $capacityConfigPath = Join-PathSafe $env:BUILD_SOURCESDIRECTORY "BI_Platform_Project\zz_FabricCapacity\capacity-config.json"
        if (-not $capacityConfigPath) {
            $capacityConfigPath = Join-PathSafe $scriptLocation "..\..\zz_FabricCapacity\capacity-config.json"
        }
        
        if ($capacityConfigPath -and (Test-Path $capacityConfigPath)) {
            $capacityConfig = Get-Content $capacityConfigPath -Raw | ConvertFrom-Json
            # Use NonProd capacity for CI/CD builds
            $nonProdCapacity = $capacityConfig.capacities | Where-Object { $_.name -eq "NonProd" } | Select-Object -First 1
            if ($nonProdCapacity -and $nonProdCapacity.premiumCapacityId) {
                $premiumCapacityId = $nonProdCapacity.premiumCapacityId
                Write-PipelineMessage "Found Premium Capacity ID from config: $premiumCapacityId" -Type Debug
            }
        }
    } catch {
        Write-PipelineMessage "Could not read capacity config: $($_.Exception.Message)" -Type Debug
    }
    
    # WorkspaceId is optional - script can create workspace if not provided
    $hasPremiumCredentials = $tenantId -and $clientId -and $clientSecret
    
    if ($hasPremiumCredentials) {
        try {
            $premiumScriptPaths = @(
                (Join-PathSafe $scriptLocation "Extract-BimViaPremium.ps1"),
                (Join-PathSafe $scriptLocation "..\Extract-BimViaPremium.ps1"),
                (Join-PathSafe $env:BUILD_SOURCESDIRECTORY "BI_Platform_Project\SharedResource\Scripts\Extract-BimViaPremium.ps1")
            ) | Where-Object { $_ }
            
            $premiumScriptPath = $premiumScriptPaths | Where-Object { Test-Path $_ } | Select-Object -First 1
            
            if ($premiumScriptPath) {
                Write-PipelineMessage "Using Power BI Premium workspace method (works on Microsoft-hosted agents)" -Type Info
                Write-PipelineMessage "This method uploads PBIX to Premium workspace and extracts via XMLA" -Type Info
                
                $premiumArgs = @{
                    PbixPath = $pbixFile.FullName
                    OutputPath = $ModelSrcPath
                    TenantId = $tenantId
                    ClientId = $clientId
                    ClientSecret = $clientSecret
                }
                
                # Add optional parameters
                if ($workspaceId) {
                    $premiumArgs['WorkspaceId'] = $workspaceId
                }
                if ($premiumCapacityId) {
                    $premiumArgs['PremiumCapacityId'] = $premiumCapacityId
                }
                
                & $premiumScriptPath @premiumArgs
                
                $bimOutputPath = Join-Path $ModelSrcPath "model.bim"
                if (Test-Path $bimOutputPath) {
                    $extractionSuccess = $true
                    $extractionMethod = "Power BI Premium Workspace (XMLA)"
                    Write-PipelineMessage "Premium workspace extraction successful" -Type Success
                } else {
                    throw "BIM file not created by Premium workspace method"
                }
            } else {
                Write-PipelineMessage "Extract-BimViaPremium.ps1 script not found" -Type Warning
            }
        } catch {
            Write-PipelineMessage "Premium workspace extraction failed: $($_.Exception.Message)" -Type Warning
            Write-PipelineMessage "Ensure you have Premium capacity and Service Principal configured" -Type Info
        }
    } else {
        Write-PipelineMessage "Premium credentials not available" -Type Info
        Write-PipelineMessage "Required variables from Contoso-PowerBI-Secrets group:" -Type Info
        Write-PipelineMessage "  - TenantId" -Type Info
        Write-PipelineMessage "  - ServicePrincipalClientId" -Type Info
        Write-PipelineMessage "  - ServicePrincipalSecret OR pbi-svc-user-password" -Type Info
        Write-PipelineMessage "Optional: PBI_WORKSPACE_ID (will create Build workspace if not provided)" -Type Info
        Write-PipelineMessage "Alternative naming: PBI_TENANT_ID, PBI_CLIENT_ID, PBI_CLIENT_SECRET" -Type Info
        Write-PipelineMessage "Skipping Premium method. See documentation for setup instructions." -Type Info
    }
}

# Step 5: Native PowerShell extraction (final fallback - known limitations)
if (-not $extractionSuccess) {
    Write-PipelineMessage "Step 5: Attempting Native PowerShell extraction..." -Type Section
    Write-PipelineMessage "NOTE: This method has known limitations - PBIX files use XPress9 compression" -Type Warning
    Write-PipelineMessage "If this fails, ensure Premium Workspace method credentials are configured" -Type Info
    
    try {
        # Look for native extraction script
        $nativeScriptPaths = @(
            (Join-PathSafe $scriptLocation "Extract-BimNative.ps1"),
            (Join-PathSafe $scriptLocation "..\Extract-BimNative.ps1"),
            (Join-PathSafe $env:BUILD_SOURCESDIRECTORY "BI_Platform_Project\SharedResource\Scripts\Extract-BimNative.ps1")
        ) | Where-Object { $_ }
        
        $nativeScriptPath = $nativeScriptPaths | Where-Object { Test-Path $_ } | Select-Object -First 1
        
        if ($nativeScriptPath) {
            $bimOutputPath = Join-Path $ModelSrcPath "model.bim"
            Write-PipelineMessage "Running native PowerShell extraction script..." -Type Info
            
            & $nativeScriptPath -PbixPath $pbixFile.FullName -BimOutputPath $bimOutputPath
            
            if (Test-Path $bimOutputPath) {
                $extractionSuccess = $true
                $extractionMethod = "Native PowerShell"
                Write-PipelineMessage "Native PowerShell extraction successful" -Type Success
            } else {
                throw "BIM file not created by native extraction"
            }
        } else {
            throw "Extract-BimNative.ps1 script not found"
        }
    } catch {
        Write-PipelineMessage "Native PowerShell extraction failed: $($_.Exception.Message)" -Type Error
    }
}

# Final results
if (-not $extractionSuccess) {
    Write-PipelineMessage "All extraction methods failed" -Type Error
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Red
    Write-Host "TROUBLESHOOTING GUIDE" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Red
    Write-Host ""
    Write-Host "For Azure DevOps hosted agents, use Power BI Premium Workspace method:" -ForegroundColor Yellow
    Write-Host "  1. Ensure Key Vault secret 'pbi-svc-user-password' exists" -ForegroundColor Cyan
    Write-Host "  2. Verify variable group 'Contoso-PowerBI-Secrets' contains:" -ForegroundColor Cyan
    Write-Host "     - TenantId" -ForegroundColor Gray
    Write-Host "     - ServicePrincipalClientId" -ForegroundColor Gray
    Write-Host "  3. Ensure AzureKeyVault task runs before extraction (in Build stage)" -ForegroundColor Cyan
    Write-Host "  4. Verify Service Principal has access to Premium capacity" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Alternative: Add full pbi-tools Desktop Edition to ToolList folder" -ForegroundColor Yellow
    Write-Host "  - Download from: https://github.com/pbi-tools/pbi-tools/releases" -ForegroundColor Cyan
    Write-Host "  - Place 'pbi-tools.X.X.X_win-x64.zip' in SharedResource/ToolList/" -ForegroundColor Cyan
    Write-Host "  - Note: Requires Power BI Desktop DLLs (not available on hosted agents)" -ForegroundColor Gray
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Red
    Write-Host ""
    Write-Host "##vso[task.setvariable variable=HasModelSrc]false"
    
    $duration = (Get-Date) - $startTime
    Write-ExtractionSummary -Success $false -Method "None" -ToolSource "N/A" `
        -PbixFile $pbixFile.Name -OutputPath $ModelSrcPath -FileCount 0 -Duration $duration
    
    exit 1
}

# Check and report results
$bimFile = Get-ChildItem -Path $ModelSrcPath -Filter "*.bim" -ErrorAction SilentlyContinue | Select-Object -First 1
$extractedFiles = Get-ChildItem -Path $ModelSrcPath -Recurse -File -ErrorAction SilentlyContinue

if ($bimFile -or ($extractedFiles -and $extractedFiles.Count -gt 0)) {
    if ($bimFile) {
        Write-PipelineMessage "BIM file: $($bimFile.Name)" -Type Success
    }
    
    Write-PipelineMessage "Extracted $($extractedFiles.Count) file(s) to ModelSrc" -Type Success
    
    # Show structure
    Write-Host ""
    Write-Host "ModelSrc Structure:" -ForegroundColor Cyan
    Get-ChildItem -Path $ModelSrcPath -Recurse | ForEach-Object {
        $relativePath = $_.FullName.Replace($ModelSrcPath, "").TrimStart([IO.Path]::DirectorySeparatorChar)
        Write-Host "  $relativePath" -ForegroundColor Gray
    }
    
    # Copy to OutputBimFile if specified
    if ($OutputBimFile -and $bimFile) {
        $outputDir = Split-Path $OutputBimFile -Parent
        if ($outputDir -and -not (Test-Path $outputDir)) {
            New-Item -ItemType Directory -Path $outputDir -Force | Out-Null
        }
        Copy-Item -Path $bimFile.FullName -Destination $OutputBimFile -Force
        Write-PipelineMessage "BIM copied to: $OutputBimFile" -Type Success
    }
    
    # Set Azure DevOps variables
    Write-Host "##vso[task.setvariable variable=ModelSrcPath]$ModelSrcPath"
    Write-Host "##vso[task.setvariable variable=HasModelSrc]true"
    
    # Determine tool source for summary
    $toolSource = if ($useRepositoryTool) { 'Repository ToolList folder' } 
                  elseif ($useDotNetTool) { '.NET global tool' } 
                  elseif ($useDownloadedTool) { 'Downloaded from GitHub' }
                  else { 'Unknown' }
    
    $duration = (Get-Date) - $startTime
    Write-ExtractionSummary -Success $true -Method $extractionMethod -ToolSource $toolSource `
        -PbixFile $pbixFile.Name -OutputPath $ModelSrcPath -FileCount $extractedFiles.Count -Duration $duration
    
} else {
    Write-PipelineMessage "No files were extracted" -Type Error
    Write-Host "##vso[task.setvariable variable=HasModelSrc]false"
    
    $duration = (Get-Date) - $startTime
    Write-ExtractionSummary -Success $false -Method $extractionMethod -ToolSource "N/A" `
        -PbixFile $pbixFile.Name -OutputPath $ModelSrcPath -FileCount 0 -Duration $duration
    
    exit 1
}

# Cleanup temporary files if requested
if ($CleanupTemp) {
    Write-PipelineMessage "Cleaning up temporary files..." -Type Info
    $tempFiles = @("$env:TEMP\pbi-tools.zip", "$env:TEMP\TabularEditor.zip", "$env:TEMP\dotnet-install.ps1")
    foreach ($file in $tempFiles) {
        if (Test-Path $file) {
            Remove-Item $file -Force -ErrorAction SilentlyContinue
        }
    }
}

#endregion
