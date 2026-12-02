#Author: Joshua Grubbs
#Version 1.0

Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope LocalMachine -force

#Checks that the DCU-CLI.exe exisits then launches the ultility and installs dell specific updates
Function Dell-Updates {
    if (Test-Path "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe") {
    Start-Process "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/configure", "-silent", "-autoSuspendBitLocker=enable", "-userConsent=disable" `
        -WindowStyle Hidden `
        -NoNewWindow `
        -Wait
    Start-Process "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/applyUpdates", "-silent", "-reboot=disable", "-outputLog=C:\dell\logs\applyUpdates.log" `
        -WindowStyle Hidden `
        -NoNewWindow `
        -Wait
    } else {
    Start-Process "C:\Program Files\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/configure", "-silent", "-autoSuspendBitLocker=enable", "-userConsent=disable" `
        -WindowStyle Hidden `
        -NoNewWindow `
        -Wait
    Start-Process "C:\Program Files\Dell\CommandUpdate\dcu-cli.exe" `
        -ArgumentList "/applyUpdates", "-silent", "-reboot=disable", "-outputLog=C:\dell\logs\applyUpdates.log" `
        -WindowStyle Hidden `
        -NoNewWindow `
        -Wait
        }
    
    #Checks if more updates are required. If there are the script will rerun on startup/logon.
    $dcuPath = "C:\Program Files (x86)\Dell\CommandUpdate\dcu-cli.exe"
    $arguments = "/scan"
    $output = & "$dcuPath" $arguments
    if ($output -match "No updates available") {
        $output = $null
    }
    
    if ($output) {
        add-RunOnce
    }
}
#Downloads the LSUClient module and uses it to check for and install Lenovo specific updates
#Adds the script to the RunOnce directory if $updates is not empty
Function Lenovo-Updates {
    Install-Module -Name 'LSUClient' -force
    $updates = Get-LSUpdate | Where-Object { $_.Installer.Unattended }
    $updates | Save-LSUpdate -Verbose
    $updates | Install-LSUpdate -Verbose
    if ($updates) {
        add-RunOnce
    }
}
#Uses the PSWindowsUpdate to check for and install Windows specific updates
#Checks if the current updates are the same as the previous updates using a .txt file. If the .txt file
#is not found, creates it and inputs the current updates.
#Adds the script to the RunOnce directory if more updates are required
Function Windows-Updates {
    Install-Module PSWindowsUpdate -force
    Import-Module PSWindowsUpdate
    Write-Host "Checking for updates..."
    $currentUpdates = Get-WindowsUpdate
    $updateSummary = $currentUpdates | Select-Object Title, KB, Size, IsDownloaded | Out-String
    if ($updateSummary) {
        if (Test-Path "$PSScriptRoot\PastUpdates.txt") {
            $pastUpdateSummary = Get-Content -Path "$PSScriptRoot\PastUpdates.txt" -Raw
            write-host "Gathering data from PastUpdates.txt"
            if ($updateSummary.Trim() -eq $pastUpdateSummary.Trim()) {
                Write-Host "Updates are the same, ending function"
                Remove-Item -Path "$PSScriptRoot\PastUpdates.txt" -Force
                return
            }
        }
            write-host "Updates are different, continuing to install and creating PastUpdates.txt"
            Set-Content -Path "$PSScriptRoot\PastUpdates.txt" -Value $updateSummary
            Install-WindowsUpdate -MicrosoftUpdate -AcceptAll -AutoReboot
            add-RunOnce
    } else {
        Write-Host "No updates avaliable"
        Remove-Item -Path "$PSScriptRoot\PastUpdates.txt" -Force
    }
}


#Only works for Lenovo or Dell branded computers
#Checks the brand of the machine and calls the correct function
#Windows-Updates will be the only function that automatically restarts on completion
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
    
    #Remove the 2 following lines if you don't want Windows Updates to run
    #Write-Host "Starting Windows Updates. The computer may restart once complete"
    #Windows-Updates
}

#Used to add the script to the RunOnce registry entry if more updates are needed after a restart.
Function add-RunOnce {
    $registryPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce"
    $name = "AutoUpdater"
    $value = "$PSScriptRoot\AutoUpdater.bat"

    try {
    Get-ItemProperty -Path $registryPath -Name $name -ErrorAction Stop
    write-host "Entry already exists."
    } catch {
    New-ItemProperty -Path $registryPath -Name $name -Value $value -PropertyType String -Force
    write-host "Entry does not exist, creating entry."
    }
}

if (Test-Path "$PSScriptRoot\StartAutoUpdater.bat") {
    All-Updates
    Remove-Item -Path "$PSScriptRoot\StartAutoUpdater.bat" -Force
    shutdown /r /t 120
} else {
@'
@echo off
SET "scriptDir=%~dp0"
powershell -Command "Start-Process -WindowStyle Hidden -Verb RunAs powershell.exe -ArgumentList '-NoExit','-ExecutionPolicy Bypass','-File \"%scriptDir%AutoUpdater.ps1\"'"
'@ | Set-Content -Path "$PSScriptRoot\StartAutoUpdater.bat" -Encoding ASCII

Start-Process -FilePath "$PSScriptRoot\StartAutoUpdater.bat" -WindowStyle Hidden
}

