#Written 5-27-26 by Joshua Grubbs
#Version 10
#Description: Takes employee information from an excel sheet sent via email and checks grabs additional info from the active directory. That info is then deposited into a excel sheet which can be used for next steps in auditing process. 

#Instructions for use:
#Ensure line 31 matches the outlook file the employee transfer report is emailed to from HR.

Import-Module ImportExcel -Force

#Declaring Varaibles
$Path = $PWD.Path
$transferList = @()
$LogName = Get-Date -Format "yyyyMMdd_HHmmss"

#Start Logging
Start-Transcript "$Path\\Logs\$Logname.txt"

#Error Notes
#Downloaded previous days email attachement (Should be fixed, requires more testing) 10/10
#Does not detect most recent email, try having it retry download if not found. (Should be fixed, requires more testing) 10/10
#Disabled for inactivity not working (Should be fixed, requires more testing) 10/10

#To-Do
#Runs without errors 14/14

#Update log
#6/23/26 Changed line 254 from "continue" to "return" to address issue. Specific issue is if the final user on the report has no AD account the final report was not being created. 

function Get-EmailFile{
#Import file from outlook
# --- Configuration ---
$savePath = "$Path\Imports"
$targetFolderName = "HR Reports" #Update as needed to the outlook folder email is sent too. 
$subjectFilter = "Employee Transfers"
$senderFilter = ""
$maxItems = 20
$maxRetries = 5
$retryDelay = 2
$attempt = 0

#To run for a specific date remove the hashtag from the second line and change it to the target date. 
$date = Get-Date -Format "MM/dd/yyyy"
#$date = "08/07/2026"

# --- Start Outlook ---

do {
    try {
        $outlook = New-Object -ComObject Outlook.Application
        break
    }
    catch {
        if ($attempt -ge $maxRetries) {
            throw "Failed to start Outlook COM after multiple attempts."
        }
        Write-Host "Outlook busy, retrying in $retryDelay seconds..."
        Start-Sleep -Seconds $retryDelay
        $attempt++
    }
} while ($true)

$namespace = $outlook.GetNamespace("MAPI")

# --- Navigate to Inbox > HR Reports ---
$inbox = $namespace.GetDefaultFolder(6)  # 6 = Inbox
$targetFolder = $null

foreach ($folder in $inbox.Folders) {
    if ($folder.Name -eq $targetFolderName) {
        $targetFolder = $folder
        break
    }
}

if (-not $targetFolder) {
    Write-Host "Folder 'HR Reports' not found." -ForegroundColor Red
    return
}

# --- Get messages sorted newest first ---
$messages = $targetFolder.Items
$messages.Sort("[ReceivedTime]", $true)


# --- Iterate only top N messages ---
$retryCount = 0
if ($retryCount -lt 5){
    while(-not $targetMessage) {

        $message = $messages.GetFirst()
        $count = 0
        $targetMessage = $null

        while ($message -ne $null -and $count -lt $maxItems) {

            # Ensure MailItem
            if ($message.Class -eq 43) {

                # Subject filter
                if ($message.Subject -like "*$subjectFilter*") {

                    # Sender filter
                    if ($message.SenderEmailAddress -like "*$senderFilter*") {

                        if ($message.ReceivedTime -like "$date *") {

                            # Attachment check
                            if ($message.Attachments.Count -gt 0) {
                                $targetMessage = $message
                                break
                            }
                        }
                    }
                }
            }

            $message = $messages.GetNext()
            $count++
        }
        $retryCount++
    }
}

#Validate result
if (-not $targetMessage) {
    Write-Host "No matching email found in top $maxItems messages." -ForegroundColor Yellow
    return
}

Write-Host "Found email:"
Write-Host "Subject: $($targetMessage.Subject)"
Write-Host "Received: $($targetMessage.ReceivedTime)"

#Save attachments
foreach ($attachment in $targetMessage.Attachments) {

    if ($attachment.FileName -like "*.xlsx") {

        $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
        $newFileName = "$timestamp" + "_" + $attachment.FileName
        $filePath = Join-Path $savePath $newFileName

        Write-Host "Saving: $newFileName"
        $attachment.SaveAsFile($filePath)
    }
}

Write-Host "Download complete."

#Releasing the Outlook objects made earlier

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($message) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($messages) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($targetFolder) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($inbox) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null

[GC]::Collect()
[GC]::WaitForPendingFinalizers()

#Returing Timestamp variable for later use
return $timestamp
}

function Get-PreviousDay{
#Import stored info from yesterday
try {
    $previousDay = "$Path\PreviousEmployeeIDs.csv"
    $previousIDs = @()

    if (Test-Path $previousDay) {
        $previousIDs = Import-Csv $previousDay | Select-Object -ExpandProperty EmployeeID
    }
} catch {
    throw "Failed to import PreviousEmplooyeeIDs.csv"
    }
    return $previousIDs
}

function Get-Import{
#Get current days file information for import later
try {
    $file = Get-ChildItem "$Path\Imports\$timestamp*.xlsx" |
            Sort-Object LastWriteTime -Descending |
            Select-Object -First 1
    write-host "$Path\Imports\$timestamp*.xlsx"
    if (!$file){
        throw "File path variable is empty"
        }
        } catch {
        write-host $file
        throw "Cound not find today's file"
    }
    return $file
}

function Transform-CSV{
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Open($file.FullName)
        $worksheet = $workbook.Worksheets.Item(1)  # assumes first sheet
        # Remove top row (metadata)
        $worksheet.Rows.Item(1).Delete()
        #Detect and remove uneeded headers
        $usedRange = $worksheet.UsedRange
        $columnCount = $usedRange.Columns.Count
        $requiredHeaders = @(
            "Empl ID",
            "Latest Dept ID",
            "Latest Cost Center",
            "Latest Job Title",
            "New Manager ID"
        )

        #Loop backwards when deleting
        for ($col = $columnCount; $col -ge 1; $col--) {
            $header = $worksheet.Cells.Item(1, $col).Text.Trim()
            if (-not ($requiredHeaders -contains $header)) {
                Write-Host "Removing unwanted column: $header"
                $worksheet.Columns.Item($col).Delete()
            }
        }

        #Save cleaned file as CSV
        $csvPath = [System.IO.Path]::ChangeExtension($file.FullName, ".csv")
        $workbook.SaveAs($csvPath, 6)  # 6 = xlCSV

        #Cleanup
        $workbook.Close($false)
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($worksheet) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

    } Catch {
        throw "Excel COM failed to covert: " + $_
        }
}

function Run-Report{
    #Import information for current day
    #Pull Employee and Manager ID and check for existence
    #Pull SAMACCOUNTNAME for employee and manager
    Import-Csv "$Path\imports\$Timestamp*.csv" |
    Select-Object "Empl ID", "Latest Dept ID", "Latest Cost Center", "Latest Job Title", "New Manager ID" |
    Where-Object {
        $currentID = $_.'Empl ID'
        #Delete duplicates from previous day
        $currentID -and ($currentID -notin $previousIDs)
    } |
    ForEach-Object {
            $Employee = $_
            Try {
                Write-Host "Grabbing user Details"
                $userID = $Employee.'Empl ID'
                $users = Get-ADUser -Filter { employeeID -eq $userID } -Properties employeeID, description, samaccountname, comment
                # --- Skip if no users found ---
                if (-not $users) {
                    Write-Host "No user found for EmployeeID: $userID - Skipping" -ForegroundColor Yellow
                    return
                }
                Write-Host "Grabbing manager SamAccountName"
                $managerID = $Employee.'New Manager ID'
                $manager = Get-ADUser -Filter "employeeID -eq '$managerID'" -Properties samaccountname |
                           Select-Object -First 1
            }
            Catch {
                throw "Failed to access Active Directory"
            }
            # --- Process users ---
            #Check if any employees have "Disabled for Inactivity" in description
            foreach ($user in $users) {
                Write-Host "Checking if user is disabled for inactivity"
                $desc = $user.description.Trim()
                if ($desc -like "*Disabled*for Inactivity*") {
                    $tempDescription = $desc
                    write-host "User is Disabled" -ForegroundColor DarkYellow
                }
                else {
                    $tempDescription = $Employee.'Latest Cost Center'
                }
                Write-Host "Creating Object"
                $transferList += [pscustomobject]@{
                    description       = $tempDescription
                    department        = $Employee.'Latest Cost Center'
                    employeeID        = $Employee.'Empl ID'
                    title             = $Employee.'Latest Job Title'
                    samAccountName    = $user.samaccountname
                    Manager           = if ($manager) { $manager.samaccountname } else { $null }
                    departmentNumber  = $Employee.'Latest Dept ID'
                }
            }
        }

        try {
                $outputPath = "$Path\Completes\$($file.BaseName).csv"
                $transferList | Export-Csv -Path $outputPath -NoTypeInformation

            #Importing than exporting Emp ID's for previous day checker
            Import-Csv "$Path\imports\$Timestamp*.csv" |
            Select-Object @{Name='EmployeeID';Expression={$_.'Empl ID'}} |
            Export-Csv -Path "$Path\PreviousEmployeeIDs.csv" -NoTypeInformation
        } catch {
        throw "Failed to export information"
        }
}

    #Run UpdateDepartment script (Optional addition)

    #Calling of functions and main class area
    
    Try {
        $timestamp = Get-EmailFile
        $previousIDs = Get-PreviousDay
        $file = Get-Import
        Transform-CSV
        Run-Report
        write-host "Script Complete" -ForegroundColor Green
        Stop-Transcript
    } Catch {
        Write-Host "The Following Error Has Occured: $_" -ForegroundColor Red
        Write-Host "Emergency cleanup of created objects" -ForegroundColor DarkYellow
        try {
        Write-Host "Shutting down outlook objects" -ForegroundColor DarkYellow
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($message) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($messages) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($targetFolder) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($inbox) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
        Write-host "Shutdown Complete" -ForegroundColor Green
        } catch {
            Write-host "Shutdown Failed" -ForegroundColor Red
        }
        try {
        Write-Host "Shutting down Excel objects" -ForegroundColor DarkYellow
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($worksheet) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
        Write-Host "Shutdown Complete" -ForegroundColor Green
        } catch {
            Write-host "Shutdown Failed" -ForegroundColor Red
        }
        Stop-Transcript
        pause
}
