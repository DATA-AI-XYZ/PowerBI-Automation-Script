<#
.SYNOPSIS
    Extracts .bim file from PBIX using native PowerShell (no external dependencies).

.DESCRIPTION
    A PBIX file is a ZIP archive containing a compressed DataModel file.
    This script extracts and decompresses the DataModel to produce a .bim JSON file.
    Use this as a fallback when pbi-tools is unavailable.

.PARAMETER PbixPath
    Path to the PBIX file.

.PARAMETER BimOutputPath
    Path where the extracted .bim file will be saved.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PbixPath,

    [Parameter(Mandatory = $true)]
    [string]$BimOutputPath
)

$ErrorActionPreference = 'Stop'

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Native BIM Extraction (Zero Dependencies)" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

if (-not (Test-Path $PbixPath)) {
    throw "PBIX file not found: $PbixPath"
}

Write-Host "PBIX File: $PbixPath" -ForegroundColor Yellow
Write-Host "Output: $BimOutputPath" -ForegroundColor Yellow

try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($PbixPath)

    # Find DataModel entry
    $dataModelEntry = $zip.Entries | Where-Object { $_.Name -eq 'DataModel' }

    if (-not $dataModelEntry) {
        throw "DataModel not found in PBIX (may be a thin report without embedded model)"
    }

    Write-Host "Found DataModel entry, extracting..." -ForegroundColor Cyan

    # Read compressed DataModel
    $stream = $dataModelEntry.Open()
    $ms = New-Object System.IO.MemoryStream
    $stream.CopyTo($ms)
    $compressedBytes = $ms.ToArray()
    $stream.Close()
    $ms.Close()

    # Attempt to decompress using DeflateStream (skip 2-byte zlib header)
    # NOTE: PBIX files use XPress9 compression, which PowerShell's DeflateStream cannot handle
    # This method will fail for most modern PBIX files. Use Premium Workspace method instead.
    try {
        $compressedStream = New-Object System.IO.MemoryStream(
            $compressedBytes, 2, ($compressedBytes.Length - 2)
        )
        $deflateStream = New-Object System.IO.Compression.DeflateStream(
            $compressedStream,
            [System.IO.Compression.CompressionMode]::Decompress
        )

        $outputStream = New-Object System.IO.MemoryStream
        $deflateStream.CopyTo($outputStream)
        $decompressedBytes = $outputStream.ToArray()
    } catch {
        Write-Host "[ERROR] Native PowerShell cannot decompress PBIX DataModel" -ForegroundColor Red
        Write-Host "Reason: PBIX files use XPress9 compression, which requires Power BI Desktop DLLs" -ForegroundColor Yellow
        Write-Host "Solution: Use one of these methods instead:" -ForegroundColor Yellow
        Write-Host "  1. Power BI Premium Workspace method (recommended for Azure DevOps)" -ForegroundColor Cyan
        Write-Host "  2. pbi-tools (requires Power BI Desktop installed)" -ForegroundColor Cyan
        Write-Host "  3. Tabular Editor (requires Power BI Desktop installed)" -ForegroundColor Cyan
        Write-Host ""
        Write-Host "For Azure DevOps hosted agents, configure Premium credentials:" -ForegroundColor Yellow
        Write-Host "  - TenantId" -ForegroundColor Gray
        Write-Host "  - ServicePrincipalClientId" -ForegroundColor Gray
        Write-Host "  - pbi-svc-user-password (from Key Vault)" -ForegroundColor Gray
        throw "Native extraction failed: PBIX uses XPress9 compression (not supported by PowerShell). Use Premium Workspace method instead."
    }

    # Convert to string (UTF-16 LE encoded)
    $bimJson = [System.Text.Encoding]::Unicode.GetString($decompressedBytes)

    # Find JSON start (skip metadata bytes)
    $jsonStart = $bimJson.IndexOf('{')
    if ($jsonStart -gt 0) {
        $bimJson = $bimJson.Substring($jsonStart)
    }

    # Ensure output directory exists
    $outputDir = Split-Path $BimOutputPath -Parent
    if ($outputDir -and -not (Test-Path $outputDir)) {
        New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
    }

    # Write BIM file
    [System.IO.File]::WriteAllText($BimOutputPath, $bimJson)
    
    Write-Host "[OK] BIM extracted: $BimOutputPath" -ForegroundColor Green
    Write-Host "##vso[task.setvariable variable=BimPath]$BimOutputPath"
}
finally {
    if ($zip) { $zip.Dispose() }
    if ($deflateStream) { $deflateStream.Dispose() }
    if ($outputStream) { $outputStream.Dispose() }
}

