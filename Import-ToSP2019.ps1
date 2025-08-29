<#
.SYNOPSIS
    Imports a document library from a local export into SharePoint 2019 using PnP.PowerShell.
.DESCRIPTION
    This script reads data exported by Export-FromSP2010.ps1 (files, metadata.csv, columns.csv)
    and imports it into a SharePoint 2019 library. It creates the library and custom columns
    if they don't exist. Its key feature is the ability to preserve original author, editor,
    and timestamps using a system update. It is designed for robustness with integrity checks,
    throttling, and resumability.
.PARAMETER SiteUrl
    The URL of the target SharePoint 2019 site.
.PARAMETER LibraryName
    The name of the document library to create/use in the target site.
.PARAMETER ImportPath
    The UNC path to the shared network folder where the exported data is stored.
.EXAMPLE
    .\Import-ToSP2019.ps1 -SiteUrl "https://sp2019.company.com/sites/migration" -LibraryName "Migrated Documents" -ImportPath "\\fileserver\migration"
#>
param(
    [Parameter(Mandatory=$true)]
    [string]$SiteUrl,
    [Parameter(Mandatory=$true)]
    [string]$LibraryName,
    [Parameter(Mandatory=$true)]
    [string]$ImportPath
)

# --- Script Configuration ---
$ErrorActionPreference = "Stop"
$LogTimestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$SuccessLogPath = Join-Path -Path $ImportPath -ChildPath "import_success_$($LogTimestamp).log"
$ErrorLogPath = Join-Path -Path $ImportPath -ChildPath "import_error_$($LogTimestamp).log"
$ProcessedFilesLogPath = Join-Path -Path $ImportPath -ChildPath "import_processed_files.log"
$MetadataCsvPath = Join-Path -Path $ImportPath -ChildPath "metadata.csv"
$ColumnsCsvPath = Join-Path -Path $ImportPath -ChildPath "columns.csv"
$ThrottlingDelay = 100 # Milliseconds to wait between file uploads

# --- Function Definitions ---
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

function Connect-ToSharePoint {
    param($TargetSiteUrl)

    Write-Host "Connecting to SharePoint site: $TargetSiteUrl"
    # This assumes modern authentication (e.g., via a browser pop-up).
    # For unattended scripts, consider using -Credentials or other PnP Connect parameters.
    Connect-PnPOnline -Url $TargetSiteUrl -UseWebLogin
    $context = Get-PnPContext
    Write-Host "Successfully connected to site: $($context.Web.Title)"
}

function Prepare-DestinationLibrary {
    param(
        [Parameter(Mandatory=$true)]
        [string]$TargetLibraryName
    )

    Write-Host "Preparing destination library '$TargetLibraryName'..."
    $existingLibrary = Get-PnPList -Identity $TargetLibraryName -ErrorAction SilentlyContinue
    if (-not $existingLibrary) {
        Write-Host "Library not found. Creating '$TargetLibraryName'..."
        New-PnPList -Title $TargetLibraryName -Template DocumentLibrary | Out-Null
        Write-Log -Message "Created document library '$TargetLibraryName'." -LogPath $SuccessLogPath
    } else {
        Write-Host "Library '$TargetLibraryName' already exists."
    }

    # Create columns from schema file
    if (-not (Test-Path $ColumnsCsvPath)) {
        throw "Columns schema file not found at '$ColumnsCsvPath'."
    }
    $columns = Import-Csv $ColumnsCsvPath
    foreach ($column in $columns) {
        $field = Get-PnPField -List $TargetLibraryName -Identity $column.InternalName -ErrorAction SilentlyContinue
        if (-not $field) {
            Write-Host "Creating column '$($column.Title)'..."
            Add-PnPFieldFromXml -List $TargetLibraryName -FieldXml $column.SchemaXml
            Write-Log -Message "Created column '$($column.Title)' in library '$TargetLibraryName'." -LogPath $SuccessLogPath
        }
    }
    Write-Host "Destination library preparation complete."
}

function Import-LibraryContent {
    param(
        [Parameter(Mandatory=$true)]
        [string[]]$ProcessedFiles
    )

    if (-not (Test-Path $MetadataCsvPath)) {
        throw "Metadata file not found at '$MetadataCsvPath'."
    }
    $metadata = Import-Csv $MetadataCsvPath
    Write-Host "Found $($metadata.Count) items to process in metadata file."

    foreach ($item in $metadata) {
        $sourceFileRelativeUrl = $item.SourceRelativeUrl
        $destinationFileRelativePath = $item.DestinationRelativePath
        $localFilePath = Join-Path -Path $ImportPath -ChildPath $destinationFileRelativePath

        try {
            # Resumption Check
            if ($ProcessedFiles -contains $sourceFileRelativeUrl) {
                Write-Host "Skipping already imported file: $destinationFileRelativePath"
                continue
            }

            if (-not (Test-Path $localFilePath)) {
                $warningMessage = "WARNING: Source file not found at '$localFilePath'. Skipping item."
                Write-Host $warningMessage -ForegroundColor Yellow
                Write-Log -Message $warningMessage -LogPath $ErrorLogPath
                continue
            }

            # Create folder structure
            $destinationFolderUrl = (Split-Path -Path $destinationFileRelativePath -Parent).Replace("\", "/")
            if ($destinationFolderUrl) {
                Ensure-PnPFolder -List $LibraryName -FolderSiteRelativeUrl $destinationFolderUrl | Out-Null
            }

            # Upload File
            Write-Host "Uploading '$destinationFileRelativePath'..."
            $uploadedFile = Add-PnPFile -Path $localFilePath -Folder $destinationFolderUrl -Values @{ } # Upload with empty metadata first

            # Integrity Check
            $localFileSize = (Get-Item $localFilePath).Length
            if ($localFileSize -ne $uploadedFile.Length) {
                $errorMessage = "ERROR: File size mismatch for $($uploadedFile.Name). Local size: $localFileSize, SharePoint size: $($uploadedFile.Length). The file will be left in SharePoint without metadata."
                Write-Host $errorMessage -ForegroundColor Red
                Write-Log -Message $errorMessage -LogPath $ErrorLogPath
                continue # Skip metadata update for corrupt file
            }

            # Prepare metadata hashtable
            $metadataValues = @{}
            $item.psobject.Properties | ForEach-Object {
                $key = $_.Name
                $value = $_.Value
                # Exclude helper columns from the metadata update
                if ($key -notin @("SourceRelativeUrl", "DestinationRelativePath")) {
                    if (-not [string]::IsNullOrEmpty($value)) {
                        $metadataValues[$key] = $value
                    }
                }
            }

            # System Update to preserve all metadata
            Write-Host "Setting system metadata for '$($uploadedFile.Name)'..."
            Set-PnPListItem -List $LibraryName -Identity $uploadedFile.ListItemAllFields.Id -SystemUpdate -Values $metadataValues

            # Log success
            Write-Log -Message "Successfully uploaded and set metadata for: $destinationFileRelativePath" -LogPath $SuccessLogPath
            Add-Content -Path $ProcessedFilesLogPath -Value $sourceFileRelativeUrl

            # Throttling
            Start-Sleep -Milliseconds $ThrottlingDelay

        } catch {
            $errorMessage = "FATAL ERROR processing item for '$destinationFileRelativePath': $($_.Exception.Message)"
            Write-Host $errorMessage -ForegroundColor Red
            Write-Log -Message $errorMessage -LogPath $ErrorLogPath
        }
    }
}

# --- Main Execution ---
try {
    # Initial Setup
    if (-not (Get-Module -Name "PnP.PowerShell" -ListAvailable)) {
        throw "PnP.PowerShell module is not installed. Please install it by running 'Install-Module PnP.PowerShell'."
    }
    if (-not (Test-Path -Path $ImportPath)) {
        throw "Import path '$ImportPath' not found."
    }

    # Load already processed files for resumption
    $processedFiles = @()
    if (Test-Path -Path $ProcessedFilesLogPath) {
        $processedFiles = Get-Content $ProcessedFilesLogPath
        Write-Host "Loaded $($processedFiles.Count) previously imported files for resume capability."
    }

    Connect-ToSharePoint -TargetSiteUrl $SiteUrl

    # --- Step 1: Prepare Destination ---
    Prepare-DestinationLibrary -TargetLibraryName $LibraryName

    # --- Step 2: Import Content ---
    Import-LibraryContent -ProcessedFiles $processedFiles

    Write-Host "Import script finished." -ForegroundColor Green
    Write-Log -Message "Import script finished successfully." -LogPath $SuccessLogPath

} catch {
    $errorMessage = "CRITICAL SCRIPT FAILURE: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
    Write-Host $errorMessage -ForegroundColor Red
    Write-Log -Message $errorMessage -LogPath $ErrorLogPath
} finally {
    Disconnect-PnPOnline
    Write-Host "Script execution complete. Check logs in '$ImportPath' for details."
}
