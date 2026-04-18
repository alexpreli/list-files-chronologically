# ListFilesChronologically_v1.ps1
# 
# Created by: Alex Preli
# GitHub: https://github.com/alexpreli
#
# This script scans multiple drives or folders and creates a chronologically sorted list of files.
# For media files (images/videos), it extracts the EXIF capture date for accurate chronological sorting.

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Security.Principal
$Shell = New-Object -ComObject Shell.Application

# =================================================================
# CATEGORY DEFINITIONS
# =================================================================
$CategoryExtensions = @{
    "Media Photo"    = @(".jpg", ".jpeg", ".png", ".gif", ".tiff", ".raw", ".cr2", ".nef", ".heic", ".webp");
    "Media Video"    = @(".mp4", ".mov", ".avi", ".mkv", ".wmv", ".3gp", ".webm");
    "Media Audio"    = @(".mp3", ".wav", ".flac", ".ogg", ".aac");
    "Documents Text" = @(".txt", ".docx", ".pdf", ".rtf", ".odt", ".log");
    "Documents Data" = @(".xlsx", ".csv", ".json", ".xml", ".db");
    "Code Files"     = @(".html", ".css", ".js", ".py", ".vscode", ".vs", ".bak");
    "Archives"       = @(".zip", ".rar", ".7z", ".tar", ".gz", ".iso");
}
$global:MediaExtensions = $CategoryExtensions."Media Photo" + $CategoryExtensions."Media Video"
$AllCategories = $CategoryExtensions.Keys | Sort-Object

# =================================================================
# ADMIN CHECK FUNCTION
# =================================================================
Function Test-Administrator {
    $CurrentUser = [Security.Principal.WindowsIdentity]::GetCurrent()
    $Principal = New-Object Security.Principal.WindowsPrincipal($CurrentUser)
    return $Principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# =================================================================
# CORE FUNCTIONS
# =================================================================
Function Get-AccurateFileDate {
    Param([System.IO.FileInfo]$File)
    $Extension = $File.Extension.ToLower()
    $DateTaken = $null
    $SourceDate = "LastWriteTime"
    if ($global:MediaExtensions -contains $Extension) {
        try {
            $Folder = $Shell.Namespace($File.DirectoryName)
            $Item = $Folder.ParseName($File.Name)
            $DateTakenString = $Folder.GetDetailsOf($Item, 12)
            if ($DateTakenString) {
                $DateTaken = [DateTime]::Parse($DateTakenString)
                $SourceDate = "EXIF/DateTaken"
            }
        }
        catch {}
    }
    if ($null -eq $DateTaken) { $DateTaken = $File.LastWriteTime }
    return [PSCustomObject]@{
        RealDate   = $DateTaken
        SourceDate = $SourceDate
        FileName   = $File.Name
        FullPath   = $File.FullName
        Drive      = $File.PSDrive.Root
        SizeMB     = [math]::Round($File.Length / 1MB, 2)
    }
}

# =================================================================
# USER INPUT FUNCTION
# =================================================================
Function Get-UserInputs {
    $CurrentStep = 1
    $CategoryName = $null
    $Extensions = @()
    $TypeName = ""
    $ScanLocations = @()
    $OutputFile = $null
    
    while ($true) {
        $WarningMsg = ""
        $SkipStep2 = $false

        # ---------------------------
        # Step 1: Category selection
        # ---------------------------
        if ($CurrentStep -le 1) {
            $CurrentStep = 1
            while ($true) {
                Clear-Host
                Write-Host "#########################################################" -ForegroundColor Red
                Write-Host "# List Files Chronologically v1.0                       #" -ForegroundColor Red
                Write-Host "# (Multi-Drive Scanning Tool)                           #" -ForegroundColor Red
                Write-Host "# Created by: https://github.com/alexpreli              #" -ForegroundColor Cyan
                Write-Host "#########################################################" -ForegroundColor Red

                Write-Host "`nThis script scans multiple drives or folders specified by you and creates a single, perfectly chronologically sorted list." -ForegroundColor Yellow
                Write-Host "`nKey Features:" -ForegroundColor Yellow
                Write-Host " * Accuracy: For images/videos (.jpg, .mp4, etc.), it extracts true capture date (EXIF)." -ForegroundColor Yellow
                Write-Host " * Universality: For documents, uses modification date." -ForegroundColor Yellow
                Write-Host " * Safety: Only lists data. No files are moved or deleted." -ForegroundColor Yellow
                Write-Host "`n" -NoNewline
                Write-Host "[!] BE AWARE: Your files and data could be sensitive. Don't expose your data to unauthorized parties." -ForegroundColor Magenta
                Write-Host "`n" -NoNewline
                Write-Host "[!] WARNING: This script is designed for scanning external drives (USB, CD/DVD, external SSD/HDD, SD cards, floppy disks)." -ForegroundColor Yellow
                Write-Host "Scanning internal drives may take significantly longer time and it may cause system instability." -ForegroundColor Yellow

                Write-Host "`n-- 1. Select File Category --" -ForegroundColor Green
                $i = 1
                $OptionMap = @{}
                foreach ($Category in $AllCategories) {
                    Write-Host "$i) $Category ($($CategoryExtensions.$Category.Count) extensions): $($CategoryExtensions.$Category -join ', ')"
                    $OptionMap[$i] = $Category
                    $i++
                }
                Write-Host "$i) Custom/Other File Extensions"
                $OptionMap[$i] = "Custom"

                Write-Host "`nE) Exit"

                if ($WarningMsg) { Write-Host $WarningMsg -ForegroundColor Yellow }
                $SelectedCategory = Read-Host "Enter option (1-$i or E to exit)"
                $WarningMsg = ""

                if ($SelectedCategory -match "^[Ee]$") {
                    Write-Host "`nExiting script..." -ForegroundColor Red
                    exit
                }
                if ($SelectedCategory -as [int] -and $OptionMap.ContainsKey([int]$SelectedCategory)) {
                    $CategoryName = $OptionMap[[int]$SelectedCategory]

                    if ($CategoryName -eq "Custom") { $SkipStep2 = $true }
                    $CurrentStep = 2
                    break
                }
                else {
                    $WarningMsg = "Invalid selection. Enter a number 1-$i or E to exit."
                }
            }
        }

        # ----------------------------
        # Step 2: Extension selection
        # ----------------------------
        if ($CurrentStep -eq 2) {
            $WarningMsg = ""
            if ($CategoryName -eq "Custom") { $SkipStep2 = $true }
            
            if ($SkipStep2) {
                while ($true) {
                    Clear-Host
                    Write-Host "`n-- CUSTOM EXTENSION SELECTION --" -ForegroundColor Cyan
                    Write-Host "Enter your custom file extension (e.g. .txt or .sql)" -ForegroundColor Yellow
                    Write-Host "Or enter multiple custom file extensions separated by commas (e.g. .txt,.sql,.log)" -ForegroundColor Yellow
                    Write-Host "`nB) Back"
                    Write-Host "E) Exit"

                    if ($WarningMsg) { Write-Host $WarningMsg -ForegroundColor Yellow }
                    $UserExtInput = Read-Host "Choose custom extensions"
                    $WarningMsg = ""

                    if ($UserExtInput -match "^[Ee]$") {
                        Write-Host "`nExiting script..." -ForegroundColor Red
                        exit
                    }
                    if ($UserExtInput -match "^[Bb]$") { 
                        $CurrentStep = 1
                        break
                    }

                    $Extensions = $UserExtInput -split '\s*,\s*' | ForEach-Object { 
                        $_.Trim()
                    } | Where-Object { $_ -ne "" }

                    # check if extensions are empty
                    if ($Extensions.Count -eq 0) {
                        $WarningMsg = "No valid extensions entered. Please enter at least one extension."
                        continue
                    }

                    # check for duplicate extensions first (before format validation)
                    $DuplicateExts = $Extensions | Group-Object | Where-Object { $_.Count -gt 1 } | Select-Object -ExpandProperty Name
                    if ($DuplicateExts.Count -gt 0) {
                        $WarningMsg = "Duplicate extensions detected: $($DuplicateExts -join ', '). Each extension will only be scanned once, so duplicates are unnecessary."
                        continue
                    }

                    # validate extension format - must start with '.' and contain only letters (no numbers)
                    $InvalidExts = @()
                    $MissingDotExts = @()
                    foreach ($ext in $Extensions) {
                        # first check if it starts with '.'
                        if ($ext -notmatch "^\.+") {
                            $MissingDotExts += $ext
                        }
                        # then check if it matches the full pattern: starts with exactly one '.' and contains only letters after that
                        elseif ($ext -notmatch "^\.[a-zA-Z]+$" -or $ext.Length -lt 2) {
                            $InvalidExts += $ext
                        }
                    }
                
                    # show warning for extensions that don't start with '.'
                    if ($MissingDotExts.Count -gt 0) {
                        $WarningMsg = "Invalid extension format: $($MissingDotExts -join ', '). Extensions must start with '.' (dot). Examples: .txt, .jpg, .pdf"
                        continue
                    }
                
                    # show warning for other invalid formats
                    if ($InvalidExts.Count -gt 0) {
                        $WarningMsg = "Invalid extension format detected: $($InvalidExts -join ', '). Each extension must start with '.' followed by letters only (no numbers allowed). Examples: .txt, .jpg, .pdf, .docx"
                        continue
                    }

                    $TypeName = "Custom Files ($($Extensions -join ', '))"
                    $CurrentStep = 3
                    break
                }
            }
            else {
                $exts = $CategoryExtensions.$CategoryName
                while ($true) {
                    Clear-Host
                    Write-Host "`n-- 2. Select File Extension --" -ForegroundColor Green
                    Write-Host "`nSelected Category: $CategoryName" -ForegroundColor Cyan
                    Write-Host "A) All extensions in this category"
                    for ($j = 0; $j -lt $exts.Count; $j++) { Write-Host "$($j+1)) $($exts[$j])" }

                    Write-Host "`nB) Back"
                    Write-Host "E) Exit"

                    if ($WarningMsg) { Write-Host $WarningMsg -ForegroundColor Yellow }
                    $selExt = Read-Host "Choose one extension or All (A)"
                    $WarningMsg = ""

                    if ($selExt -match "^[Ee]$") {
                        Write-Host "`nExiting script..." -ForegroundColor Red
                        exit
                    }
                    if ($selExt -match "^[Bb]$") { 
                        $CurrentStep = 1
                        break
                    }
                    elseif ($selExt -match "^[Aa]$") { $Extensions = $exts; $TypeName = "$CategoryName (All)"; $CurrentStep = 3; break }
                    elseif ($selExt -as [int] -and $selExt -ge 1 -and $selExt -le $exts.Count) {
                        $Extensions = @($exts[$selExt - 1])
                        $TypeName = "$CategoryName ($($exts[$selExt-1]))"
                        $CurrentStep = 3
                        break
                    }
                    else { $WarningMsg = "Invalid option. Enter a valid number, A, B or E." }
                }
            }
        }

        # -------------------------
        # Step 3: Drives selection
        # -------------------------
        if ($CurrentStep -eq 3) {
            $WarningMsg = ""
            while ($true) {
                Clear-Host
                Write-Host "`n-- 3. Drive Locations --" -ForegroundColor Green
                Write-Host "`nEnter the drives or folders you want to scan." -ForegroundColor Yellow
                Write-Host "You can enter multiple locations separated by commas." -ForegroundColor Yellow
                Write-Host "`nExamples:" -ForegroundColor Cyan
                Write-Host "  Single drive: C:\" -ForegroundColor White
                Write-Host "  Multiple drives: C:\,D:\,E:\" -ForegroundColor White
                Write-Host "  Full folder paths: C:\Photos,D:\Backup,E:\Documents" -ForegroundColor White
                Write-Host "  Mixed: C:\,D:\Backup,E:\Photos\Birthday" -ForegroundColor White
                Write-Host "`nB) Back" -ForegroundColor Green
                Write-Host "E) Exit" -ForegroundColor Green

                if ($WarningMsg) { Write-Host $WarningMsg -ForegroundColor Yellow }

                $DriveInput = Read-Host "`Drives/Paths"
                $WarningMsg = ""

                if ($DriveInput -match "^[Ee]$") {
                    Write-Host "`nExiting script..." -ForegroundColor Red
                    exit
                }
                if ($DriveInput -match "^[Bb]$") { 
                    $CurrentStep = 2
                    break
                }

                $ScanLocations = $DriveInput -split '\s*,\s*' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }

                # duplicates verification
                $DuplicateDrives = $ScanLocations | Group-Object | Where-Object { $_.Count -gt 1 } | Select-Object -ExpandProperty Name
                if ($DuplicateDrives.Count -gt 0) {
                    $WarningMsg = "Duplicate entries detected: $($DuplicateDrives -join ', '). Please enter unique drives/paths."
                    continue
                }

                # verify that all paths exists
                $InvalidPaths = $ScanLocations | Where-Object { -not (Test-Path $_) }
                if ($InvalidPaths.Count -gt 0) {
                    $WarningMsg = "Invalid paths: $($InvalidPaths -join ', ')"
                    continue
                }

                if ($ScanLocations.Count -eq 0) {
                    $WarningMsg = "Enter at least one valid path."
                    continue
                }

                $CurrentStep = 4
                break
            }
        }


        # -------------------------
        # Step 4: Output file
        # -------------------------
        if ($CurrentStep -eq 4) {
            $UserDesktop = [Environment]::GetFolderPath("Desktop")
            $DefaultOutput = Join-Path $UserDesktop "ChronologicalReport.csv"
            $WarningMsg = ""
            while ($true) {
                Clear-Host
                Write-Host "`n-- 4. Output CSV File --" -ForegroundColor Green
                Write-Host "Press Enter to use default path:" -ForegroundColor Yellow
                Write-Host "    $DefaultOutput" -ForegroundColor Cyan
                Write-Host "Or enter full path to save CSV"
                Write-Host "`nB) Back"
                Write-Host "E) Exit"
                if ($WarningMsg) { Write-Host $WarningMsg -ForegroundColor Yellow }

                $OutputFile = Read-Host "Output file path"
                $WarningMsg = ""
                if ($OutputFile -match "^[Ee]$") {
                    Write-Host "`nExiting script..." -ForegroundColor Red
                    exit
                }
                if ($OutputFile -match "^[Bb]$") { 
                    $CurrentStep = 3
                    break
                }
                if ([string]::IsNullOrWhiteSpace($OutputFile)) { $OutputFile = $DefaultOutput }

                $OutDir = Split-Path $OutputFile -Parent

                if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = $OutputFile }

                if (!(Test-Path $OutDir)) {
                    if ($OutDir -match "^[A-Z]:\\$") {
                        $WarningMsg = "Drive exists but directory is root. Using root."
                        Write-Host $WarningMsg -ForegroundColor Yellow
                    }
                    else {
                        $WarningMsg = "Directory does not exist. Creating..."
                        Write-Host $WarningMsg -ForegroundColor Yellow
                        try {
                            New-Item -Path $OutDir -ItemType Directory -Force | Out-Null
                        }
                        catch {
                            $WarningMsg = "Cannot create directory: $_.Exception.Message"
                            continue
                        }
                    }
                }

                if (Test-Path $OutDir) { 
                    $CurrentStep = 5
                    break
                }
                else { $WarningMsg = "Invalid path. Please enter a valid folder."; continue }
            }
        }

        # if all steps are complete (CurrentStep = 5), return the result
        if ($CurrentStep -eq 5) {
            return @{
                'Locations'  = $ScanLocations
                'Extensions' = $Extensions
                'TypeName'   = $TypeName
                'Output'     = $OutputFile
            }
        }
    }
}


# =================================================================
# MAIN EXECUTION LOOP
# =================================================================

# check if running as Administrator at startup
$IsAdmin = Test-Administrator
if (-not $IsAdmin) {
    Clear-Host
    Write-Host "#########################################################" -ForegroundColor Red
    Write-Host "# UNIFIED DIGITAL CHRONOLOGY v1.0                       #" -ForegroundColor Red
    Write-Host "# (Multi-Drive Scanning Tool)                           #" -ForegroundColor Red
    Write-Host "#########################################################" -ForegroundColor Red
    Write-Host "`n=========================================================" -ForegroundColor Yellow
    Write-Host "[!] WARNING: Script is not running as Administrator" -ForegroundColor Yellow
    Write-Host "=========================================================" -ForegroundColor Yellow
    Write-Host "`nIt is recommended to run the script as Administrator for:" -ForegroundColor Yellow
    Write-Host " * Full access to all drives and folders" -ForegroundColor Cyan
    Write-Host " * Writing CSV files to any location (including Desktop)" -ForegroundColor Cyan
    Write-Host " * Copying files to any location" -ForegroundColor Cyan
    Write-Host "`nTo run as Administrator:" -ForegroundColor Green
    Write-Host "1. Close this PowerShell terminal" -ForegroundColor White
    Write-Host "2. Right-click PowerShell and select 'Run as Administrator'" -ForegroundColor White
    Write-Host "3. Run the script again" -ForegroundColor White
    Write-Host "`nThe script will continue without Administrator rights," -ForegroundColor Yellow
    Write-Host "but permission issues may occur at certain locations." -ForegroundColor Yellow
    Write-Host "`nPress Enter to continue..." -ForegroundColor Yellow
    Read-Host | Out-Null
    Clear-Host
}

while ($true) {
    Clear-Host
    $Parameters = Get-UserInputs
    if ($null -eq $Parameters) { Write-Host "`nExiting..." -ForegroundColor Red; exit }

    $ChronologicalList = New-Object System.Collections.Generic.List[object]
    $AllExtensions = $Parameters.Extensions

    Write-Host "`n=========================================================" -ForegroundColor DarkYellow
    Write-Host "STARTING SCAN: File type: $($Parameters.TypeName)" -ForegroundColor DarkYellow
    Write-Host "Extensions: $($AllExtensions -join ", ")"
    Write-Host "=========================================================" -ForegroundColor DarkYellow

    foreach ($Location in $Parameters.Locations) {
        if (Test-Path -Path $Location) {
            Write-Host "`nScanning: $Location..."
            $StartTime = Get-Date
            $AllFiles = @()
            $ErrorCount = 0
            
            foreach ($ext in $AllExtensions) {
                $Errors = @()
                # collect files and errors separately
                $Files = Get-ChildItem -Path $Location -File -Recurse -Force -ErrorAction SilentlyContinue -ErrorVariable +Errors |
                Where-Object { $_.Extension.ToLower() -eq $ext.ToLower() }
                $AllFiles += $Files
                
                # count access denied errors
                $AccessErrors = $Errors | Where-Object { $_.Exception.Message -like "*Access*" -or $_.Exception.Message -like "*denied*" -or $_.Exception.Message -like "*Permission*" }
                $ErrorCount += $AccessErrors.Count
            }
            
            # display warning if access errors occurred
            if ($ErrorCount -gt 0) {
                Write-Host "`n[!] WARNING: Some folders could not be accessed (permission denied)." -ForegroundColor Yellow
                Write-Host "Total access errors: $ErrorCount" -ForegroundColor Yellow
                Write-Host "If you need to scan protected folders (like System folders), run the script as Administrator." -ForegroundColor Yellow
                Write-Host "Found files in accessible folders will still be scanned." -ForegroundColor Cyan
            }
            $DriveList = New-Object System.Collections.Generic.List[object]
            $TotalFiles = $AllFiles.Count
            $Counter = 0
            foreach ($File in $AllFiles) {
                $FileData = Get-AccurateFileDate -File $File
                $ChronologicalList.Add($FileData)
                $DriveList.Add($FileData)
                $Counter++
                if ($TotalFiles -gt 0) {
                    Write-Progress -Activity "Scanning $Location" -Status "$Counter of $TotalFiles files processed" -PercentComplete (($Counter / $TotalFiles) * 100)
                }
            }
            $EndTime = Get-Date
            Write-Host "`nFinished in $($EndTime - $StartTime). Files found: $($DriveList.Count)"

            if ($DriveList.Count -gt 0) {
                $SortedDrive = $DriveList | Sort-Object RealDate
                $StartDate = $SortedDrive[0].RealDate.ToString("dd/MM/yyyy")
                $EndDate = $SortedDrive[-1].RealDate.ToString("dd/MM/yyyy")
                Write-Host "`nDrive $Location"
                Write-Host "Start date: $StartDate  End date: $EndDate`n"
            }
            else {
                Write-Host "`nDrive $Location"
                Write-Host "No files found for this drive.`n"
            }
        }
        else {
            Write-Warning "`nLocation '$Location' not found. Skipped."
        }
    }

    if ($ChronologicalList.Count -eq 0) {
        Write-Host "`nNo files found for $($Parameters.TypeName)." -ForegroundColor Red
        Write-Host "`nPress Enter to return to the main menu..."
        Read-Host | Out-Null
        Clear-Host 
        continue
    }

    # ask user for the full list in the terminal (only if files were found)
    $ListedInTerminal = $false
    while ($true) {
        $Answer = Read-Host "`nDo you want to list all files in chronological order in terminal? (Y/N)"
        if ($Answer -match "^[Yy]$") {
            $ListedInTerminal = $true
            $ChronologicalList | Sort-Object RealDate | ForEach-Object {
                $DateStr = $_.RealDate.ToString("dd/MM/yyyy")
                Write-Host "$($_.FileName) - $DateStr - Drive $($_.Drive)"
            }
            break
        }
        elseif ($Answer -match "^[Nn]$") {
            $ListedInTerminal = $false
            break
        }
        else {
            Write-Host "Invalid option. Please enter Y for Yes or N for No." -ForegroundColor Yellow
        }
    }

    Write-Host "`nSorting and exporting..."
    $SortedList = $ChronologicalList | Sort-Object RealDate
    
    try {
        $SortedList | Export-Csv -Path $Parameters.Output -NoTypeInformation -Delimiter ";" -ErrorAction Stop
        Write-Host "`n--- FINAL REPORT ---" -ForegroundColor Yellow
        Write-Host "`nSaved to: $($Parameters.Output)" -ForegroundColor White
        Write-Host "Total files: $($ChronologicalList.Count)"

        $MinDate = $SortedList | Select-Object -First 1
        $MaxDate = $SortedList | Select-Object -Last 1
        Write-Host "`nFrom: $($MinDate.RealDate)  ($($MinDate.FileName))"
        Write-Host "To:   $($MaxDate.RealDate)  ($($MaxDate.FileName))"
    }
    catch {
        Write-Host "`nERROR: Failed to export CSV file!" -ForegroundColor Red
        Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "`nPossible causes:" -ForegroundColor Yellow
        Write-Host " * File is open in another program (Excel, etc.)" -ForegroundColor Yellow
        Write-Host " * Insufficient permissions to write to the location" -ForegroundColor Yellow
        Write-Host " * Path is invalid or folder doesn't exist" -ForegroundColor Yellow
        Write-Host "`nPress Enter to return to the main menu..." -ForegroundColor Yellow
        Read-Host | Out-Null
        Clear-Host
        continue
    }

    # -------------------------
    # Step 5: Copy sorted files
    # -------------------------
    $UserDesktop = [Environment]::GetFolderPath("Desktop")
    while ($true) {
        if (-not $ListedInTerminal) { Clear-Host }
        Write-Host "`n-- 5. Copy Sorted Files --" -ForegroundColor Green
        Write-Host "Do you wish to copy the sorted files to a specific path?" -ForegroundColor Yellow
        Write-Host "`n"
        Write-Host "[!] BE AWARE: Copying files can fill your device storage. Make sure you have enough free space." -ForegroundColor Magenta
        Write-Host "`n"

        Write-Host "Press Enter to use $UserDesktop as default target folder."
        Write-Host "Or type a full folder path (e.g. D:\SortedChronology)"
        Write-Host "`n"
        Write-Host "B) I don't want to copy files. Back to main menu."
        Write-Host "E) Exit"
    
        $TargetPath = Read-Host "Destination path"

        # if the user presses E, exit script
        if ($TargetPath -match "^[Ee]$") {
            Write-Host "`nExiting script..." -ForegroundColor Red
            exit
        }
        # if the user presses B, go back to main menu
        if ($TargetPath -match "^[Bb]$") {
            Clear-Host
            break
        }

        if ([string]::IsNullOrWhiteSpace($TargetPath)) { $TargetPath = $UserDesktop }

        $FolderName = "ChronologicalFiles_" + (Get-Date -Format "yyyyMMdd_HHmmss")
        $FinalPath = Join-Path $TargetPath $FolderName

        try {
            New-Item -Path $FinalPath -ItemType Directory -Force | Out-Null
            Write-Host "`nCreated folder: $FinalPath" -ForegroundColor Cyan

            Write-Host "Copying files... Please do not interrupt the process."
            $CopiedCount = 0
            foreach ($item in $SortedList) {
                $Source = $item.FullPath
                if (Test-Path $Source) {
                    $Destination = Join-Path $FinalPath $item.FileName
                    try {
                        Copy-Item -Path $Source -Destination $Destination -Force
                        $CopiedCount++
                        Write-Progress -Activity "Copying files" -Status "$CopiedCount / $($SortedList.Count)" -PercentComplete (($CopiedCount / $SortedList.Count) * 100)
                    }
                    catch {
                        Write-Warning "Failed to copy: $Source"
                    }
                }
            }
            Write-Host "`nCopied $CopiedCount files to $FinalPath" -ForegroundColor Green
        }
        catch {
            Write-Host "`nError: Cannot create or write to folder. $_" -ForegroundColor Red
        }

        Write-Host "`nPress Enter to return to the main menu..."
        Read-Host | Out-Null
        Clear-Host
        break
    }

}
