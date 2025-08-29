<#
.SYNOPSIS
    Exports a SharePoint 2010 document library's files, metadata, and structure.
.DESCRIPTION
    This script connects to a SharePoint 2010 farm to export a complete document library.
    It replicates the folder structure, downloads all files, and extracts metadata into a CSV file.
    It also saves the schema of custom columns. The script is designed to be robust,
    with features for integrity checking, handling locked files, and resuming after an interruption.
.PARAMETER SiteUrl
    The URL of the SharePoint 2010 site containing the document library.
.PARAMETER LibraryName
    The title of the document library to export.
.PARAMETER ExportPath
    The UNC path to a shared network folder where the exported data will be stored.
.EXAMPLE
    .\Export-FromSP2010.ps1 -SiteUrl "http://sp2010.company.local" -LibraryName "Shared Documents" -ExportPath "\\fileserver\migration"
#>
param(
    [Parameter(Mandatory=$true)]
    [string]$SiteUrl,
    [Parameter(Mandatory=$true)]
    [string]$LibraryName,
    [Parameter(Mandatory=$true)]
    [string]$ExportPath
)

# --- Script Configuration ---
$ErrorActionPreference = "Stop"
$LogTimestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$SuccessLogPath = Join-Path -Path $ExportPath -ChildPath "export_success_$($LogTimestamp).log"
$ErrorLogPath = Join-Path -Path $ExportPath -ChildPath "export_error_$($LogTimestamp).log"
$ProcessedFilesLogPath = Join-Path -Path $ExportPath -ChildPath "export_processed_files.log"
$MetadataCsvPath = Join-Path -Path $ExportPath -ChildPath "metadata.csv"
$ColumnsCsvPath = Join-Path -Path $ExportPath -ChildPath "columns.csv"

# --- Function Definitions ---

function Add-PSSnapin-SharePoint {
    if (-not (Get-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue)) {
        Write-Host "Adding SharePoint PowerShell Snap-in..."
        Add-PSSnapin "Microsoft.SharePoint.PowerShell"
    }
}

function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]
        [string]$Message,
        [Parameter(Mandatory=$true)]
        [string]$LogPath
    )
    $logEntry = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] - $Message"
    Add-Content -Path $LogPath -Value $logEntry
}

function Export-LibraryStructure {
    param($SourceLibrary)

    Write-Host "Exporting library column structure..."
    $customFields = $SourceLibrary.Fields | Where-Object {
        -not $_.FromBaseType -and $_.Hidden -eq $false -and $_.ReadOnlyField -eq $false
    }

    # Export SchemaXml for each custom field
    $customFields | Select-Object @{Name="Title"; Expression={$_.Title}}, @{Name="InternalName"; Expression={$_.InternalName}}, @{Name="SchemaXml"; Expression={$_.SchemaXml}} | Export-Csv -Path $ColumnsCsvPath -NoTypeInformation -Encoding UTF8
    Write-Log -Message "Successfully exported structure for $($customFields.Count) custom columns to $($ColumnsCsvPath)." -LogPath $SuccessLogPath
    Write-Host "Column structure export complete."
}

function Export-LibraryContent {
    param(
        [Parameter(Mandatory=$true)]
        $SourceLibrary,
        [Parameter(Mandatory=$true)]
        [string[]]$ProcessedFiles
    )

    $metadata = @()
    $spQuery = New-Object Microsoft.SharePoint.SPQuery
    $spQuery.ViewAttributes = "Scope='Recursive'"
    $spQuery.RowLimit = 2000 # Batch size
    $caml = '<OrderBy Override="TRUE"><FieldRef Name="ID"/></OrderBy>'
    $spQuery.Query = $caml

    Write-Host "Starting content export. This may take a while..."
    $itemCount = $SourceLibrary.ItemCount
    Write-Host "Total items to process: $itemCount"

    do {
        $listItems = $SourceLibrary.GetItems($spQuery)
        $spQuery.ListItemCollectionPosition = $listItems.ListItemCollectionPosition
        $batchCount = $listItems.Count
        Write-Host "Processing a batch of $batchCount items..."

        foreach ($item in $listItems) {
            $file = $item.File
            $fileRelativePath = $file.ServerRelativeUrl.Replace($SourceLibrary.RootFolder.ServerRelativeUrl, "").TrimStart("/")
            $localFilePath = Join-Path -Path $ExportPath -ChildPath $fileRelativePath

            try {
                # Resumption Check
                if ($ProcessedFiles -contains $file.ServerRelativeUrl) {
                    Write-Host "Skipping already processed file: $($file.Name)"
                    continue
                }

                # Locked File Check
                if ($file.CheckOutStatus -ne "None") {
                    $warningMessage = "WARNING: File is checked out by $($file.CheckedOutByUser.LoginName) and will be skipped. Path: $($file.ServerRelativeUrl)"
                    Write-Host $warningMessage -ForegroundColor Yellow
                    Write-Log -Message $warningMessage -LogPath $ErrorLogPath
                    continue
                }

                # Create local directory structure
                $localFileDir = Split-Path -Path $localFilePath -Parent
                if (-not (Test-Path -Path $localFileDir)) {
                    New-Item -ItemType Directory -Path $localFileDir | Out-Null
                }

                # Download file
                $fileBytes = $file.OpenBinary()
                [System.IO.File]::WriteAllBytes($localFilePath, $fileBytes)

                # Integrity Check
                $localFileSize = (Get-Item $localFilePath).Length
                if ($localFileSize -ne $file.Length) {
                    $errorMessage = "ERROR: File size mismatch for $($file.Name). SharePoint size: $($file.Length), Local size: $localFileSize. Deleting corrupt local file."
                    Write-Host $errorMessage -ForegroundColor Red
                    Write-Log -Message $errorMessage -LogPath $ErrorLogPath
                    Remove-Item -Path $localFilePath -Force
                    continue
                }

                # Collect Metadata
                $itemMetadata = [ordered]@{
                    "SourceRelativeUrl" = $file.ServerRelativeUrl
                    "DestinationRelativePath" = $fileRelativePath
                    "Author" = $item["Author"].LookupValue
                    "Created" = $item["Created"].ToUniversalTime().ToString("o") # ISO 8601 format
                    "Editor" = $item["Editor"].LookupValue
                    "Modified" = $item["Modified"].ToUniversalTime().ToString("o") # ISO 8601 format
                }

                # Add custom fields to metadata
                $item.Fields | ForEach-Object {
                    $field = $_
                    if (-not $field.FromBaseType -and $field.Hidden -eq $false -and $field.ReadOnlyField -eq $false) {
                        if ($item.Properties.ContainsKey($field.InternalName)) {
                           $itemMetadata[$field.InternalName] = $item[$field.InternalName]
                        }
                    }
                }

                $metadata += New-Object PSObject -Property $itemMetadata

                # Log success
                Write-Log -Message "Successfully downloaded and verified: $($file.ServerRelativeUrl)" -LogPath $SuccessLogPath
                Add-Content -Path $ProcessedFilesLogPath -Value $file.ServerRelativeUrl

            } catch {
                $errorMessage = "FATAL ERROR processing file $($file.Name): $($_.Exception.Message)"
                Write-Host $errorMessage -ForegroundColor Red
                Write-Log -Message $errorMessage -LogPath $ErrorLogPath
            }
        }
    } while ($spQuery.ListItemCollectionPosition -ne $null)

    # Export all collected metadata to CSV
    if ($metadata.Count -gt 0) {
        $metadata | Export-Csv -Path $MetadataCsvPath -NoTypeInformation -Encoding UTF8
        Write-Log -Message "Successfully exported metadata for $($metadata.Count) items to $($MetadataCsvPath)." -LogPath $SuccessLogPath
        Write-Host "Metadata export complete."
    } else {
        Write-Host "No new files were processed to generate a metadata file."
    }
}


# --- Main Execution ---
try {
    # Initial Setup
    Add-PSSnapin-SharePoint
    if (-not (Test-Path -Path $ExportPath)) {
        Write-Host "Export path not found. Creating directory: $ExportPath"
        New-Item -ItemType Directory -Path $ExportPath | Out-Null
    }

    # Load already processed files for resumption
    $processedFiles = @()
    if (Test-Path -Path $ProcessedFilesLogPath) {
        $processedFiles = Get-Content $ProcessedFilesLogPath
        Write-Host "Loaded $($processedFiles.Count) previously processed files for resume capability."
    }

    $spWeb = Get-SPWeb -Identity $SiteUrl
    $sourceLibrary = $spWeb.Lists[$LibraryName]

    if (-not $sourceLibrary) {
        throw "Library '$LibraryName' not found at site '$SiteUrl'."
    }
    if ($sourceLibrary.BaseType -ne "DocumentLibrary") {
        throw "'$LibraryName' is not a document library."
    }

    Write-Host "Successfully connected to Site: $($spWeb.Title), Library: $($sourceLibrary.Title)"

    # --- Step 1: Export Structure (if not already done) ---
    if (-not (Test-Path $ColumnsCsvPath)) {
        Export-LibraryStructure -SourceLibrary $sourceLibrary
    } else {
        Write-Host "Columns file '$ColumnsCsvPath' already exists. Skipping structure export."
    }

    # --- Step 2: Export Content ---
    Export-LibraryContent -SourceLibrary $sourceLibrary -ProcessedFiles $processedFiles

    Write-Host "Export script finished." -ForegroundColor Green
    Write-Log -Message "Export script finished successfully." -LogPath $SuccessLogPath

} catch {
    $errorMessage = "CRITICAL SCRIPT FAILURE: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
    Write-Host $errorMessage -ForegroundColor Red
    Write-Log -Message $errorMessage -LogPath $ErrorLogPath
} finally {
    if ($spWeb) {
        $spWeb.Dispose()
    }
    Write-Host "Script execution complete. Check logs in '$ExportPath' for details."
}
