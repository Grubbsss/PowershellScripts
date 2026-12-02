#Author: Joshua Grubbs
#This script creates an automated process for certain tasks that are required after a fresh Windows OS installation. This includes resetting the default administrator password, updating a dell/lenovo computer and the OS, renaming the computer, etc. More tasks can be added by inserting new functions and updating the switch statement at the bottom of the file. 
#Version 2.0

Function Rename_Comp {
    #Rename the computer
    $renameComp = read-host "Enter the computer name"
    try {
        Rename-Computer -NewName $renameComp -ErrorAction Stop
        write-host "The computer has been renamed" -ForegroundColor green
    } catch {
        write-host $($_.Exception.Message) -ForegroundColor red
        write-host "Rename Failed" -ForegroundColor red
    }
}

Function Change_Admin {
    param (
    $plainText1 = "place",
    $plainText2 = "holder"
    )
        #Change the Administrator Password
        while ($plainText1 -cne $plainText2) {
        $password = Read-Host "Enter The New Password" -AsSecureString
        $password2 = Read-Host "Enter The Password Agian." -AsSecureString
        $plainText1 = [System.Net.NetworkCredential]::new("", $password).Password
        $plainText2 = [System.Net.NetworkCredential]::new("", $password2).Password
        if ($plainText1 -cne $plainText2) {
            write-host "Passwords do not match" -ForegroundColor red
            }
        }
    $UserAccount = Get-LocalUser -Name "Administrator"
    try {
        $UserAccount | Set-LocalUser -Password $password -ErrorAction Stop
        write-host "Admin Password has been set." -ForegroundColor green
    } catch {
        write-host $($_.Exception.Message) -ForegroundColor red
        write-host "Admin Password Change Failed." -ForegroundColor red
    }
}

Function Change_Lanschool {
    $channel = read-host "Please Enter The New Channel Number"
    write-host "Changing Channel..."
    $channelCommand = "$PSScriptRoot\setChannel.exe"
    $process = [Diagnostics.Process]::Start($channelCommand,$channel)
    $process.WaitForExit()
}

function Bulk_User_Remove {
    # Excluded profiles
$ExcludedProfiles = "*Windows*", "*default*", "*Public*", "*Admin*"

try {
    # Get all User profile folders
    $UserProfiles = Get-ChildItem "C:\Users" | Where-Object {
        $excluded = $false
        foreach ($exclude in $ExcludedProfiles) {
            if ($_.Name -like $exclude) {
                $excluded = $true
                break
            }
        }
        -not $excluded
    }

    # Filter the list of folders to only include those that are not associated with local user accounts
    $NonLocalProfiles = $UserProfiles | Where-Object { $_.Name -notin $(Get-LocalUser).Name }

    # Initialize an empty array to store profiles to be removed
    $ProfilesToRemove = @()

    # Add profiles to be removed to the list
    foreach ($profile in $NonLocalProfiles) {
        $ProfilesToRemove += $profile.FullName
    }

    if ($ProfilesToRemove.Count -gt 0) {
        Write-Output "Profiles marked for deletion:"
        $ProfilesToRemove | ForEach-Object { Write-Output $_ }

        # Prompt to delete all identified profiles
        $confirmation = Read-Host "Do you want to delete all identified profiles? (Y/N)"
        if ($confirmation -eq "Y" -or $confirmation -eq "y") {
            foreach ($profilePath in $ProfilesToRemove) {
                try {
                    # Remove the profile
                    $profileToRemove = Get-CimInstance -Class Win32_UserProfile | Where-Object { $_.LocalPath -eq $profilePath }
                    $profileToRemove | Remove-CimInstance -ErrorAction Stop  # Remove -WhatIf to perform actual user removal.
                } catch {
                    Write-Warning "Could not remove profile at ${profilePath}: $($_.Exception.Message)"
                }
            }
            Write-Output "All identified profiles have been processed."
        } else {
            Write-Output "No profiles were deleted."
        }
    } else {
        Write-Output "No profiles to be removed."
    }
} catch {
    Write-Error $_
}

}

Function Dell-Updates {
    if (Test-Path "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe") {
    Start-Process "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/configure", "-silent", "-autoSuspendBitLocker=enable", "-userConsent=disable" `
        -Wait
    Start-Process "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/applyUpdates", "-silent", "-reboot=disable", "-outputLog=C:\dell\logs\applyUpdates.log" `
        -Wait
    } else {
    Start-Process "C:\Program Files\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/configure", "-silent", "-autoSuspendBitLocker=enable", "-userConsent=disable" `
        -Wait
    Start-Process "C:\Program Files\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/applyUpdates", "-silent", "-reboot=disable", "-outputLog=C:\dell\logs\applyUpdates.log" `
        -Wait
    }
}

Function Lenovo-Updates {
    Install-Module -Name 'LSUClient' -force
    $updates = Get-LSUpdate
    $updates | Install-LSUpdate -Verbose
}

Function Windows-Updates {
    Install-Module PSWindowsUpdate -force
    Import-Module PSWindowsUpdate
    Write-Host "Checking for updates..."
    if (Get-WindowsUpdate) {
    Install-WindowsUpdate -MicrosoftUpdate -AcceptAll -AutoReboot
    } else {
    Write-Host "No updates avaliable"
    }
}

#Only works for Lenovo or Dell branded computers
Function All-Updates {
    Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force
    $brand = (Get-WmiObject Win32_BIOS).Manufacturer

    try {
        if ($brand -eq "Dell Inc.") {
            Write-Host "Dell computer detected, running Dell Command Update"
            Dell-Updates
            Write-Host "Dell command update complete" -ForegroundColor Green
        } elseif ($brand -eq "LENOVO") {
            Write-Host "Lenovo computer detected, running system update."
            Lenovo-Updates
            Write-Host "System update complete" -ForegroundColor Green
        } else {
            throw "Brand is not recognized"
        }
    } catch {
        Write-Host "System specific updates have failed." -ForegroundColor Red
    }

    Write-Host "Starting Windows Updates. The computer will restart once complete"

    Windows-Updates

}

while ($true) {
    write-host 
    "
    1 - Rename Computer
    2 - Change Admin Password
    3 - Change Name & Password
    4 - Change Lanschool Channel
    5 - Bulk User Remove
    6 - Full System Update
    7 - Restart Computer
    0 - Exit"

    $choice = read-host "Please select an option"

    switch ($choice) {

        1{
            Rename_Comp
        }

        2{
            Change_Admin
        }

        3{
            Rename_Comp
            Change_Admin
        }

        4{
            Change_Lanschool
        }
    
        5{
            Bulk_User_Remove
        }

        6{
            All-Updates
        }
        
        7{
            shutdown /r /t 3
        }
    
        0{
            write-host "Script Ended."
            exit
        }
    }
}

