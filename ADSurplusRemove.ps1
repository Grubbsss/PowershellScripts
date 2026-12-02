#Author: Joshua Grubbs
#This script will take all tags from an excel document and remove them from the active directory.
#Be sure to keep all entries in the first column of the excel sheet in descending order.
#Note - This script will only accept Asset Tags that are 5 characters. Tags with more or less than 5 characters should be removed manually.

Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope LocalMachine -force
Install-Module -Name ImportExcel -Confirm:$false -force
Import-Module -Name ImportExcel -force
#Enter File Name Here
$FileName = "SurplusRemoval.xlsx"

#Finds the excel file using $FileName Variable
Try { 
    $FilePath = Get-ChildItem -Path "./$FileName" -ErrorAction Stop
} Catch {
    #If it fails to find the file outputs the following and ends the script
    Write-Host "Could not find $FileName" -ForegroundColor Red
    throw "Make sure the file name is correct"
    }


#Creates an Excel object, then opens the specified workbook to read from
$ExcelObj = New-Object -comobject Excel.Application
$ExcelWorkBook = $ExcelObj.Workbooks.Open("$FilePath")
$ExcelWorkSheet = $ExcelWorkBook.Sheets.Item("SurplusList")

#Starts a loop that reads the first cell column in descending order. 
#If the varaible $AssetTag is empty, indicating the end of the excel file, the loop will end.
#It will then check the AD for a computer matching the $AssetTag and check that the $AssetTag is 5 characters.
#It will take the name of the AD entry and set that to $CurrentComputer, then remove it from the AD
$AssetTag = 1
$RowNum = 1
$DomainName = ""
While (![string]::IsNullOrEmpty($AssetTag)) {
    $AssetTag = $ExcelWorkSheet.cells.Item($RowNum, 1).text
    if ([string]::IsNullOrEmpty($AssetTag)) {
        break
    }
    $CurrentComputer = Get-ADComputer -Filter "Name -like '*$AssetTag*'" -Server $DomainName | select-object -expandproperty name
    if ($CurrentComputer -eq $null -or $AssetTag.ToString().length -ne 5){
        Write-Host "$AssetTag could not be removed" -ForegroundColor Red
        $ExcelWorkSheet.cells.Item($RowNum, 3) = "$AssetTag could not be removed"
#Detects if a asset tag has multiple entries in the AD. It then splits the two entries and removes both
    }elseif ($CurrentComputer.count -gt 1) {
        $MultiComputer = $CurrentComputer.Split(" ")
        for ($i = 0; $i -lt $CurrentComputer.length; $i++) {
            Write-Host "Removing: " $MultiComputer[$i] -ForegroundColor Green
            Remove-ADComputer -Identity $MultiComputer[$i] -Confirm:$false -ErrorVariable +errs
            if ($errs.Count -eq 0) {
                $ExcelWorkSheet.cells.Item($RowNum, 3) = "$MultiComputer[$i] was removed"
            } else {
                $ErrorMessage = $errs
                $ExcelWorkSheet.cells.Item($RowNum, 3) = "$ErrorMessage"
                $errs = $null
                }
            }
    } else {
            Write-Host "Removing: " $CurrentComputer -ForegroundColor Green
            Remove-ADComputer -Identity $CurrentComputer -Confirm:$false -ErrorVariable +errs
            if ($errs.Count -eq 0) {
                $ExcelWorkSheet.cells.Item($RowNum, 3) = "$CurrentComputer was removed"
            } else {
                $ErrorMessage = $errs
                $ExcelWorkSheet.cells.Item($RowNum, 3) = "$ErrorMessage"
                $errs = 0
                }
        }
    $RowNum++
}

#Closes the Execl object and cleans
$ExcelWorkBook.Save()
$ExcelObj.Workbooks.close()
$ExcelObj.Quit()
$Excel.quit
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ExcelObj) | Out-Null

#End of script
Write-Output "Task is complete"
pause