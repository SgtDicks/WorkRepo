param(
    [switch]$SmokeTest
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$script:appsPath = "C:\apps"
$script:logFilePath = "C:\apps\repair_log.txt"
$script:ariaUrl = "https://github.com/aria2/aria2/releases/download/release-1.37.0/aria2-1.37.0-win-64bit-build1.zip"
$script:ariaZip = "C:\apps\aria2.zip"
$script:ariaFolder = "C:\apps\aria2"
$script:ariaExePath = $null
$script:bluebeamUrl = "https://www.bluebeam.com/MSIdeployx64"
$script:bbOutputFile = "C:\apps\Bluebeam21installer.zip"
$script:bbPath = "C:\apps\Bluebeam21installer"
$script:reviztoUrl = "https://update.revizto.com/v5/msi64"
$script:reviztoMsiPath = "C:\apps\Revizto_x64.msi"
$script:reviztoLogPath = "C:\apps\ReviztoInstall.log"
$script:outlookClassicUrl = "https://go.microsoft.com/fwlink/?linkid=2276500&clcid=0x409"
$script:outlookClassicInstallerPath = "C:\apps\OutlookClassicSetup.exe"
$script:mainForm = $null
$script:logBox = $null
$script:statusLabel = $null
$script:actionButtons = New-Object System.Collections.Generic.List[System.Windows.Forms.Button]
$script:statusValueLabels = @{}

function Set-Status {
    param(
        [string]$Message
    )

    if ($script:statusLabel -and $script:statusLabel.GetCurrentParent()) {
        if ($script:statusLabel.GetCurrentParent().InvokeRequired) {
            $text = $Message
            $null = $script:statusLabel.GetCurrentParent().BeginInvoke(
                [System.Windows.Forms.MethodInvoker]{
                    Set-Status -Message $text
                }
            )
            return
        }

        $script:statusLabel.Text = $Message
        $script:statusLabel.GetCurrentParent().Refresh()
    }
}

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("Info", "Success", "Warning", "Error")]
        [string]$Level = "Info"
    )

    if ([string]::IsNullOrWhiteSpace($Message)) {
        return
    }

    if ($script:logBox -and $script:logBox.InvokeRequired) {
        $text = $Message
        $severity = $Level
        $null = $script:logBox.BeginInvoke(
            [System.Windows.Forms.MethodInvoker]{
                Write-Log -Message $text -Level $severity
            }
        )
        return
    }

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    try {
        if (-not (Test-Path -LiteralPath $script:appsPath)) {
            New-Item -ItemType Directory -Path $script:appsPath -Force -ErrorAction Stop | Out-Null
        }
        Add-Content -LiteralPath $script:logFilePath -Value "[$timestamp] [$Level] $Message" -Encoding UTF8 -ErrorAction Stop
    } catch {
        # File logging must never prevent a repair action from running.
    }

    if (-not $script:logBox) {
        Write-Output "[$Level] $Message"
        return
    }

    $timestamp = Get-Date -Format "HH:mm:ss"
    $color = switch ($Level) {
        "Success" { [System.Drawing.Color]::LightGreen; break }
        "Warning" { [System.Drawing.Color]::Khaki; break }
        "Error" { [System.Drawing.Color]::LightCoral; break }
        default { [System.Drawing.Color]::Gainsboro }
    }

    $script:logBox.SelectionStart = $script:logBox.TextLength
    $script:logBox.SelectionLength = 0
    $script:logBox.SelectionColor = [System.Drawing.Color]::SkyBlue
    $script:logBox.AppendText("[$timestamp] ")
    $script:logBox.SelectionColor = $color
    $script:logBox.AppendText("$Message`r`n")
    $script:logBox.SelectionColor = $script:logBox.ForeColor
    $script:logBox.ScrollToCaret()
    $script:logBox.Refresh()
    [System.Windows.Forms.Application]::DoEvents()
}

function Write-TextBlock {
    param(
        [string]$Text,
        [ValidateSet("Info", "Success", "Warning", "Error")]
        [string]$Level = "Info"
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return
    }

    foreach ($line in ($Text -split "(`r`n|`n|`r)")) {
        if (-not [string]::IsNullOrWhiteSpace($line)) {
            Write-Log -Message $line.TrimEnd() -Level $Level
        }
    }
}

function Show-ErrorDialog {
    param(
        [string]$Title,
        [string]$Message
    )

    [System.Windows.Forms.MessageBox]::Show(
        $script:mainForm,
        $Message,
        $Title,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
}

function Confirm-Action {
    param(
        [string]$Message
    )

    $result = [System.Windows.Forms.MessageBox]::Show(
        $script:mainForm,
        "$Message`r`n`r`nDo you want to proceed?",
        "Confirm Action",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )

    if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
        return $true
    }

    Write-Log -Message "Operation canceled by user." -Level "Warning"
    return $false
}

function Select-FolderPath {
    param(
        [string]$Description
    )

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Description
    $dialog.UseDescriptionForTitle = $true
    $dialog.ShowNewFolderButton = $true

    try {
        if ($dialog.ShowDialog($script:mainForm) -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dialog.SelectedPath
        }
    } finally {
        $dialog.Dispose()
    }

    return $null
}

function Invoke-UiAction {
    param(
        [string]$Name,
        [scriptblock]$Action
    )

    try {
        Set-Status -Message "Running: $Name"
        $script:mainForm.UseWaitCursor = $true
        $script:mainForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        Write-Log -Message "Starting $Name." -Level "Info"
        [System.Windows.Forms.Application]::DoEvents()
        & $Action
        Write-Log -Message "$Name finished." -Level "Success"
        Set-Status -Message "Ready"
    } catch {
        $message = $_.Exception.Message
        Write-Log -Message "$Name failed. $message" -Level "Error"
        Set-Status -Message "Failed: $Name"
        Show-ErrorDialog -Title $Name -Message $message
    } finally {
        $script:mainForm.UseWaitCursor = $false
        $script:mainForm.Cursor = [System.Windows.Forms.Cursors]::Default
        [System.Windows.Forms.Application]::DoEvents()
    }
}

function Ensure-Directory {
    param(
        [string]$Path
    )

    if (-not (Test-Path -Path $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
        Write-Log -Message "Created directory: $Path" -Level "Success"
    }
}

function Wait-ForProcess {
    param(
        [System.Diagnostics.Process]$Process,
        [string]$Description
    )

    while (-not $Process.HasExited) {
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 200
    }

    $Process.WaitForExit()

    if ($Process.ExitCode -ne 0) {
        throw "$Description exited with code $($Process.ExitCode)."
    }
}

function Start-LoggedProcess {
    param(
        [string]$FilePath,
        [string]$Arguments,
        [string]$Description,
        [switch]$Wait,
        [switch]$RunAs
    )

    $label = if ($Description) { $Description } else { Split-Path -Path $FilePath -Leaf }
    Write-Log -Message "Launching $label." -Level "Info"

    $processArgs = @{
        FilePath = $FilePath
    }

    if ($Arguments) {
        $processArgs.ArgumentList = $Arguments
    }

    if ($RunAs) {
        $processArgs.Verb = "RunAs"
    }

    if ($Wait) {
        $processArgs.PassThru = $true
        $processArgs.Wait = $true
    }

    $process = Start-Process @processArgs

    if ($Wait -and $process.ExitCode -ne 0) {
        throw "$label exited with code $($process.ExitCode)."
    }
}

function Invoke-ConsoleCommand {
    param(
        [string]$FilePath,
        [string]$Arguments,
        [string]$Description
    )

    Write-Log -Message "Running $Description." -Level "Info"

    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $FilePath
    $startInfo.Arguments = $Arguments
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $startInfo
    $process.EnableRaisingEvents = $true

    $process.add_OutputDataReceived({
        param($sender, $eventArgs)
        if ($eventArgs.Data) {
            Write-Log -Message $eventArgs.Data -Level "Info"
        }
    })

    $process.add_ErrorDataReceived({
        param($sender, $eventArgs)
        if ($eventArgs.Data) {
            Write-Log -Message $eventArgs.Data -Level "Error"
        }
    })

    [void]$process.Start()
    $process.BeginOutputReadLine()
    $process.BeginErrorReadLine()

    Wait-ForProcess -Process $process -Description $Description
}

function Ensure-Aria2Ready {
    Ensure-Directory -Path $script:appsPath
    Ensure-Directory -Path $script:ariaFolder

    $script:ariaExePath = Get-ChildItem -Path $script:ariaFolder -Recurse -Filter "aria2c.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($script:ariaExePath) {
        Write-Log -Message "aria2 is ready: $($script:ariaExePath.FullName)" -Level "Success"
        return
    }

    Write-Log -Message "Downloading aria2 support files." -Level "Info"
    Invoke-WebRequest -Uri $script:ariaUrl -OutFile $script:ariaZip
    Write-Log -Message "Extracting aria2 support files." -Level "Info"
    Expand-Archive -Path $script:ariaZip -DestinationPath $script:ariaFolder -Force

    $script:ariaExePath = Get-ChildItem -Path $script:ariaFolder -Recurse -Filter "aria2c.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $script:ariaExePath) {
        throw "aria2c.exe not found after extraction."
    }

    Write-Log -Message "aria2 download helper is ready." -Level "Success"
}

function Initialize-SupportFiles {
    Ensure-Directory -Path $script:appsPath
    Add-Content -LiteralPath $script:logFilePath -Value "`r`n===== Repair Menu session started $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') =====" -Encoding UTF8
    Write-Log -Message "Repair Menu is ready." -Level "Success"
}

function Change-PCName {
    Write-Log -Message "Changing the PC name based on the serial number." -Level "Info"
    $serialNumber = (Get-CimInstance -ClassName Win32_BIOS).SerialNumber
    $newPCName = "RPI-$serialNumber"
    Write-Log -Message "The new PC name will be: $newPCName" -Level "Warning"

    if (Confirm-Action -Message "This will rename the computer to $newPCName and require a restart.") {
        Rename-Computer -NewName $newPCName -Force -Restart
    }
}

function Join-Domain {
    param(
        [string]$OU,
        [switch]$Restart,
        [switch]$Force
    )

    $domainName = "rootprojects.local"
    if ((Get-CimInstance Win32_ComputerSystem).PartOfDomain) {
        Write-Log -Message "This machine is already joined to a domain." -Level "Warning"
        return
    }

    $credential = Get-Credential -Message "Enter credentials to join $domainName"
    $parameters = @{
        DomainName = $domainName
        Credential = $credential
    }

    if ($OU) {
        $parameters.OUPath = $OU
    }

    if ($Restart) {
        $parameters.Restart = $true
    }

    if ($Force) {
        $parameters.Force = $true
    }

    Add-Computer @parameters
    Write-Log -Message "Domain join command completed." -Level "Success"
}

function Get-RepairEntraState {
    $output = (& dsregcmd.exe /status 2>&1 | Out-String)
    if ($LASTEXITCODE -ne 0 -or $output -notmatch '(?m)^\s*AzureAdJoined\s*:\s*(YES|NO)\s*$') {
        throw 'Unable to determine Microsoft Entra join status.'
    }
    $joined = $Matches[1] -eq 'YES'
    $computer = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
    $tenant = if ($output -match '(?m)^\s*TenantName\s*:\s*([^\r\n]+)') { $Matches[1].Trim() } else { '' }
    $auth = if ($output -match '(?m)^\s*DeviceAuthStatus\s*:\s*([^\r\n]+)') { $Matches[1].Trim() } else { 'Unavailable' }
    [pscustomobject]@{
        EntraJoined = $joined
        DomainJoined = [bool]$computer.PartOfDomain
        Domain = $computer.Domain
        Tenant = $tenant
        DeviceAuthStatus = $auth
        WorkplaceJoined = ($output -match '(?m)^\s*WorkplaceJoined\s*:\s*YES\s*$')
    }
}

function Test-RepairEntraJoin {
    $state = Get-RepairEntraState
    $description = if ($state.EntraJoined -and $state.DomainJoined) { 'Hybrid Microsoft Entra joined' }
        elseif ($state.EntraJoined) { 'Microsoft Entra joined' }
        elseif ($state.DomainJoined) { 'AD domain joined only' }
        elseif ($state.WorkplaceJoined) { 'Workplace registered (current user); not Entra joined' }
        else { 'Not joined to Microsoft Entra ID or AD' }
    $level = if ($state.EntraJoined) { 'Success' } else { 'Warning' }
    Write-Log -Message $description -Level $level
    if ($state.Tenant) { Write-Log -Message "Tenant: $($state.Tenant)" }
    if ($state.EntraJoined) { Write-Log -Message "Device authentication: $($state.DeviceAuthStatus)" }
    Set-StatusValue 'Entra' $description $(if ($state.EntraJoined) { 'Good' } else { 'Warning' })
    Set-StatusValue 'Domain' $(if ($state.DomainJoined) { "Joined: $($state.Domain)" } else { 'Not domain joined' }) $(if ($state.DomainJoined) { 'Good' } else { 'Warning' })
    [void][System.Windows.Forms.MessageBox]::Show($script:mainForm, "$description`r`nTenant: $($state.Tenant)`r`nDevice authentication: $($state.DeviceAuthStatus)", 'Entra Join Status', 'OK', 'Information')
}

function Start-RepairEntraJoin {
    $state = Get-RepairEntraState
    if ($state.EntraJoined) {
        Complete-SetupStep entra "Entra join verified"
        Write-Log -Message 'Device is already Entra joined; no changes made.' -Level 'Warning'
        Test-RepairEntraJoin
        return
    }
    if ($state.DomainJoined) {
        throw 'This PC is already joined to Active Directory. Use your hybrid join or approved domain-to-Entra migration process. No domain membership has been changed.'
    }
    $edition = (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -Name EditionID -ErrorAction Stop).EditionID
    if ($edition -match '^(Core|Starter)') { throw 'Windows Home does not support Microsoft Entra join. Upgrade to a supported edition first.' }
    if (-not [Environment]::UserInteractive -or [System.Diagnostics.Process]::GetCurrentProcess().SessionId -eq 0) {
        throw 'Entra join requires an interactive Windows desktop session.'
    }
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) { throw 'Run the Repair Menu as a local administrator.' }
    $message = "Windows will open Access work or school.`r`n`r`n1. Select Connect.`r`n2. Select Join this device to Microsoft Entra ID (not just Add account).`r`n3. Sign in with the intended organisation account and complete MFA.`r`n4. Confirm the organisation and finish.`r`n5. Return here and select Verify Microsoft Entra Join.`r`n`r`nUse your approved provisioning account. Intune auto-enrollment depends on tenant policy. Existing Windows profiles are not migrated."
    if ($state.WorkplaceJoined) { $message += "`r`n`r`nA work account is already registered for this user. Review existing connections if Windows blocks the join." }
    if (-not (Confirm-Action -Message $message)) { return }
    Start-Process 'ms-settings:workplace' -ErrorAction Stop
    Write-Log -Message 'Opened Windows Entra join workflow. Join is not yet verified; use Verify Microsoft Entra Join after authentication.' -Level 'Info'
}

function Repair-Windows {
    Write-Log -Message "This process can take 15-30 minutes and may require a restart." -Level "Warning"
    if (Confirm-Action -Message "Run DISM RestoreHealth?") {
        Invoke-ConsoleCommand -FilePath "dism.exe" -Arguments "/online /cleanup-image /restorehealth" -Description "DISM RestoreHealth"
    }
}

function Repair-SystemFiles {
    Write-Log -Message "This scan can take up to 20 minutes." -Level "Warning"
    if (Confirm-Action -Message "Run System File Checker?") {
        Invoke-ConsoleCommand -FilePath "sfc.exe" -Arguments "/scannow" -Description "System File Checker"
    }
}

function Repair-Disk {
    Write-Log -Message "This operation may take several hours and will restart the computer." -Level "Warning"
    if (Confirm-Action -Message "Run CHKDSK on C:?") {
        Invoke-ConsoleCommand -FilePath "chkdsk.exe" -Arguments "C: /F /R /X" -Description "CHKDSK"
    }
}

function Run-WindowsUpdateTroubleshooter {
    Write-Log -Message "This operation may take 5-10 minutes." -Level "Info"
    if (Confirm-Action -Message "Run Windows Update Troubleshooter?") {
        Start-LoggedProcess -FilePath "msdt.exe" -Arguments "/id WindowsUpdateDiagnostic" -Description "Windows Update Troubleshooter" -Wait
    }
}

function Check-And-Repair-DISM {
    Write-Log -Message "This process might take 30-60 minutes." -Level "Warning"
    if (Confirm-Action -Message "Run DISM CheckHealth, ScanHealth, and RestoreHealth?") {
        Invoke-ConsoleCommand -FilePath "dism.exe" -Arguments "/Online /Cleanup-Image /CheckHealth" -Description "DISM CheckHealth"
        Invoke-ConsoleCommand -FilePath "dism.exe" -Arguments "/Online /Cleanup-Image /ScanHealth" -Description "DISM ScanHealth"
        Invoke-ConsoleCommand -FilePath "dism.exe" -Arguments "/Online /Cleanup-Image /RestoreHealth" -Description "DISM RestoreHealth"
    }
}

function Reset-Network {
    Write-Log -Message "This will temporarily disrupt network connectivity." -Level "Warning"
    if (Confirm-Action -Message "Reset the network adapters and IP stack?") {
        Invoke-ConsoleCommand -FilePath "netsh.exe" -Arguments "winsock reset" -Description "Winsock reset"
        Invoke-ConsoleCommand -FilePath "netsh.exe" -Arguments "int ip reset" -Description "TCP/IP reset"
        Invoke-ConsoleCommand -FilePath "ipconfig.exe" -Arguments "/release" -Description "IP release"
        Invoke-ConsoleCommand -FilePath "ipconfig.exe" -Arguments "/renew" -Description "IP renew"
        Invoke-ConsoleCommand -FilePath "ipconfig.exe" -Arguments "/flushdns" -Description "DNS flush"
        Write-Log -Message "Network reset completed. A restart may be required." -Level "Success"
    }
}

function Run-MemoryDiagnostic {
    Write-Log -Message "This test will restart the computer." -Level "Warning"
    if (Confirm-Action -Message "Schedule Windows Memory Diagnostic?") {
        Start-LoggedProcess -FilePath "mdsched.exe" -Arguments "/f" -Description "Windows Memory Diagnostic" -RunAs
    }
}

function Run-StartupRepair {
    Write-Log -Message "This process will restart the computer and attempt to fix startup issues." -Level "Warning"
    if (Confirm-Action -Message "Boot into Windows Startup Repair?") {
        Start-LoggedProcess -FilePath "reagentc.exe" -Arguments "/boottore" -Description "Startup Repair preparation" -RunAs -Wait
        Invoke-ConsoleCommand -FilePath "shutdown.exe" -Arguments "/r /t 0" -Description "Immediate restart"
    }
}

function Run-WindowsDefenderScan {
    Write-Log -Message "This scan can take several hours." -Level "Warning"
    if (Confirm-Action -Message "Run a Windows Defender Full Scan?") {
        Start-MpScan -ScanType FullScan
        Write-Log -Message "Windows Defender Full Scan completed." -Level "Success"
    }
}

function Reset-WindowsUpdateComponents {
    Write-Log -Message "Windows Update services will be temporarily unavailable." -Level "Warning"
    if (Confirm-Action -Message "Reset Windows Update components?") {
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "stop wuauserv" -Description "Stop Windows Update service"
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "stop cryptsvc" -Description "Stop Cryptographic Services"
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "stop bits" -Description "Stop BITS"
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "stop msiserver" -Description "Stop Windows Installer service"
        Rename-Item -Path "C:\Windows\SoftwareDistribution" -NewName "SoftwareDistribution.old" -Force -ErrorAction SilentlyContinue
        Rename-Item -Path "C:\Windows\System32\catroot2" -NewName "Catroot2.old" -Force -ErrorAction SilentlyContinue
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "start wuauserv" -Description "Start Windows Update service"
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "start cryptsvc" -Description "Start Cryptographic Services"
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "start bits" -Description "Start BITS"
        Invoke-ConsoleCommand -FilePath "net.exe" -Arguments "start msiserver" -Description "Start Windows Installer service"
        Write-Log -Message "Windows Update components reset completed." -Level "Success"
    }
}

function Start-Teams {
    Write-Log -Message "Trying to find and launch Microsoft Teams." -Level "Info"

    $possiblePaths = @(
        "$env:LOCALAPPDATA\Programs\Teams\current\Teams.exe",
        "$env:LOCALAPPDATA\Packages\MSTeams_*\LocalCache\Local\Microsoft\Teams\current\Teams.exe",
        "$env:PROGRAMFILES\Teams\Teams.exe",
        "$env:PROGRAMFILES(X86)\Teams\Teams.exe",
        "$env:LOCALAPPDATA\Microsoft\Teams\current\Teams.exe",
        "$env:LOCALAPPDATA\Microsoft\Teams\Teams.exe"
    )

    $teamsPath = $null

    foreach ($path in $possiblePaths) {
        $match = Get-Item -Path $path -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($match) {
            $teamsPath = $match.FullName
            Write-Log -Message "Teams executable found at: $teamsPath" -Level "Success"
            break
        }

        Write-Log -Message "Teams executable not found at: $path" -Level "Warning"
    }

    if ($teamsPath) {
        Start-LoggedProcess -FilePath $teamsPath -Description "Microsoft Teams"
    } else {
        throw "Microsoft Teams executable not found."
    }
}

function Clear-TeamsCache {
    if (-not (Confirm-Action -Message "Delete the Teams cache?")) {
        return
    }

    Write-Log -Message "Closing Teams." -Level "Info"

    foreach ($processName in @("ms-teams", "Teams")) {
        try {
            $teamProcesses = Get-Process -Name $processName -ErrorAction SilentlyContinue
            if ($teamProcesses) {
                $teamProcesses | Stop-Process -Force
                Start-Sleep -Seconds 3
                Write-Log -Message "Closed process: $processName" -Level "Success"
            }
        } catch {
            Write-Log -Message "Failed to close process $processName. $($_.Exception.Message)" -Level "Warning"
        }
    }

    $cachePath = "$env:LOCALAPPDATA\Packages\MSTeams_*\LocalCache\Local\Microsoft\Teams"
    $cacheItems = Get-Item -Path $cachePath -ErrorAction SilentlyContinue

    if (-not $cacheItems) {
        Write-Log -Message "Teams cache path not found: $cachePath" -Level "Warning"
        return
    }

    foreach ($cacheItem in $cacheItems) {
        Remove-Item -Path $cacheItem.FullName -Recurse -Force -Confirm:$false
        Write-Log -Message "Removed Teams cache: $($cacheItem.FullName)" -Level "Success"
    }

    Write-Log -Message "Cleanup complete. Trying to launch Teams." -Level "Success"
    Start-Teams
}

function Repair-Office {
    $officeClickToRunPath = "C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"
    if (-not (Test-Path $officeClickToRunPath)) {
        throw "Microsoft Office Click-to-Run client not found. Please ensure Office is installed."
    }

    Start-LoggedProcess -FilePath $officeClickToRunPath -Arguments "scenario=Repair" -Description "Microsoft Office repair" -Wait
}

function Check-OfficeUpdates {
    $officeClickToRunPath = "C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"
    if (-not (Test-Path $officeClickToRunPath)) {
        throw "Microsoft Office Click-to-Run client not found. Please ensure Office is installed."
    }

    Start-LoggedProcess -FilePath $officeClickToRunPath -Arguments "scenario=ApplyUpdates" -Description "Office updates" -Wait
}

function Factory-Reset {
    Write-Log -Message "WARNING: All personal files, apps, and settings will be removed." -Level "Error"
    if (Confirm-Action -Message "Initiate a factory reset?") {
        Start-LoggedProcess -FilePath "systemreset.exe" -Arguments "-factoryreset" -Description "Factory Reset" -RunAs
    }
}

function Update-Windows {
    Write-Log -Message "Checking for Windows updates." -Level "Info"

    if (-not (Get-Module -ListAvailable -Name PSWindowsUpdate)) {
        Write-Log -Message "PSWindowsUpdate module not found. Installing." -Level "Warning"
        Install-Module -Name PSWindowsUpdate -Scope CurrentUser -Force
        Write-Log -Message "PSWindowsUpdate module installed successfully." -Level "Success"
    }

    Import-Module PSWindowsUpdate
    $updateOutput = Install-WindowsUpdate -AcceptAll -IgnoreReboot | Out-String
    Write-TextBlock -Text $updateOutput -Level "Info"
    Write-Log -Message "Windows update command completed." -Level "Success"
}

function List-InstalledApps {
    Write-Log -Message "Listing installed applications. This may take some time." -Level "Info"
    $registryPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )
    $output = Get-ItemProperty $registryPaths -ErrorAction SilentlyContinue |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_.DisplayName) } |
        Select-Object @{Name="Name"; Expression={$_.DisplayName}}, @{Name="Version"; Expression={$_.DisplayVersion}} -Unique |
        Sort-Object Name | Format-Table -AutoSize | Out-String
    Write-TextBlock -Text $output -Level "Info"
}

function Network-Diagnostics {
    Write-Log -Message "Performing network diagnostics." -Level "Info"

    $googleOutput = Test-Connection -ComputerName "google.com" -Count 4 | Format-Table -AutoSize | Out-String
    Write-TextBlock -Text $googleOutput -Level "Info"

    foreach ($server in @("10.60.70.11", "192.168.20.186")) {
        Write-Log -Message "Pinging local server $server." -Level "Info"
        $serverOutput = Test-Connection -ComputerName $server -Count 4 | Format-Table -AutoSize | Out-String
        Write-TextBlock -Text $serverOutput -Level "Info"
    }

    Write-Log -Message "Network diagnostics completed." -Level "Success"
}

function Map-Printer {
    param(
        [string]$PrinterIP
    )

    $printerName = "\\$PrinterIP"
    Write-Log -Message "Mapping printer at $PrinterIP." -Level "Info"
    Add-Printer -ConnectionName $printerName
    Write-Log -Message "Printer mapped successfully." -Level "Success"
}

function Open-NewPCFiles {
    Write-Log -Message "Opening New PC Files folder." -Level "Info"
    Start-LoggedProcess -FilePath "explorer.exe" -Arguments "\\RPI-AUS-FS01.rootprojects.local\RPI Admin Archive\Software\RP Files" -Description "New PC Files folder"
}

function Download-And-Open-Ninite {
    Ensure-Directory -Path $script:appsPath
    $niniteUrl = "https://ninite.com/.net4.8-.net4.8.1-7zip-chrome-vlc-zoom/ninite.exe"
    $outputPath = Join-Path -Path $script:appsPath -ChildPath "ninite.exe"

    Write-Log -Message "Downloading Ninite installer." -Level "Info"
    Invoke-WebRequest -Uri $niniteUrl -OutFile $outputPath
    Write-Log -Message "Downloaded Ninite to $outputPath" -Level "Success"
    Start-LoggedProcess -FilePath $outputPath -Description "Ninite installer" -Wait
}

function Download-MS-Teams {
    Ensure-Aria2Ready

    $teamsBootstrapperUrl = "https://go.microsoft.com/fwlink/?linkid=2243204&clcid=0x409"
    $teamsMsixUrl = "https://go.microsoft.com/fwlink/?linkid=2196106"
    $bootstrapperPath = Join-Path -Path $script:appsPath -ChildPath "Teams_bootstrapper.exe"
    $msixPath = Join-Path -Path $script:appsPath -ChildPath "teams.msix"

    Write-Log -Message "Downloading Teams Bootstrapper." -Level "Info"
    Invoke-WebRequest -Uri $teamsBootstrapperUrl -OutFile $bootstrapperPath
    Write-Log -Message "Downloaded Teams Bootstrapper to $bootstrapperPath" -Level "Success"

    Write-Log -Message "Downloading Teams MSIX package." -Level "Info"
    $teamsArgs = "-x 1 -s 1 -o `"$([System.IO.Path]::GetFileName($msixPath))`" -d `"$([System.IO.Path]::GetDirectoryName($msixPath))`" $teamsMsixUrl"
    Start-LoggedProcess -FilePath $script:ariaExePath.FullName -Arguments $teamsArgs -Description "Teams MSIX download" -Wait
    Write-Log -Message "Downloaded Teams MSIX package to $msixPath" -Level "Success"

    Write-Log -Message "Waiting for 5 seconds before installation." -Level "Info"
    Start-Sleep -Seconds 5

    Start-LoggedProcess -FilePath $bootstrapperPath -Arguments "-p -o `"$msixPath`"" -Description "Teams Bootstrapper" -Wait
    Complete-SetupStep teams "Teams bootstrapper exited successfully"
}

function Download-Agent {
    Ensure-Directory -Path $script:appsPath
    $agentUrl = "https://setup.auplatform.connectwise.com/windows/BareboneAgent/32/Main-RP_Infrastructure_Pty_Ltd_Windows_OS_ITSPlatform_TKNe0edb98f-608d-481f-99a3-8bb6465a4f61/MSI/setup"
    $agentPath = Join-Path -Path $script:appsPath -ChildPath "Main-RP_Infrastructure_Pty_Ltd_Windows_OS_ITSPlatform_TKNe0edb98f-608d-481f-99a3-8bb6465a4f61.msi"

    Write-Log -Message "Downloading First Focus Agent." -Level "Info"
    Invoke-WebRequest -Uri $agentUrl -OutFile $agentPath
    Write-Log -Message "Downloaded Agent MSI package to $agentPath" -Level "Success"
    Start-LoggedProcess -FilePath "msiexec.exe" -Arguments "/i `"$agentPath`"" -Description "First Focus Agent installer" -Wait
    Complete-SetupStep agent "MSI installer exited successfully"
}

function Download-Bluebeam21 {
    Ensure-Aria2Ready
    Ensure-Directory -Path $script:bbPath

    Write-Log -Message "Downloading Bluebeam 21 installer package." -Level "Info"
    $bluebeamArgs = "-x 16 -s 16 -o `"$([System.IO.Path]::GetFileName($script:bbOutputFile))`" -d `"$([System.IO.Path]::GetDirectoryName($script:bbOutputFile))`" $script:bluebeamUrl"
    Start-LoggedProcess -FilePath $script:ariaExePath.FullName -Arguments $bluebeamArgs -Description "Bluebeam 21 download" -Wait

    Write-Log -Message "Extracting Bluebeam installer." -Level "Info"
    Expand-Archive -Path $script:bbOutputFile -DestinationPath $script:bbPath -Force

    $bbMsi = Get-ChildItem -Path $script:bbPath -Filter "*.msi" -Recurse | Select-Object -First 1
    if (-not $bbMsi) {
        throw "MSI not found inside $($script:bbPath)."
    }

    Write-Log -Message "Running $($bbMsi.Name)." -Level "Info"
    Start-LoggedProcess -FilePath "msiexec.exe" -Arguments "/i `"$($bbMsi.FullName)`"" -Description "Bluebeam 21 installer" -Wait
    Complete-SetupStep bluebeam "MSI installer exited successfully"
}


function Download-Revizto {
    Ensure-Aria2Ready

    Write-Log -Message "This will download and silently install Revizto." -Level "Warning"
    if (-not (Confirm-Action -Message "Install Revizto?")) {
        return
    }

    if (Test-Path -Path $script:reviztoMsiPath) {
        Write-Log -Message "Removing existing Revizto installer: $($script:reviztoMsiPath)" -Level "Info"
        Remove-Item -Path $script:reviztoMsiPath -Force
    }

    Write-Log -Message "Downloading Revizto installer with aria2." -Level "Info"
    $reviztoArgs = "-x 16 -s 16 -o `"$([System.IO.Path]::GetFileName($script:reviztoMsiPath))`" -d `"$([System.IO.Path]::GetDirectoryName($script:reviztoMsiPath))`" $script:reviztoUrl"
    Start-LoggedProcess -FilePath $script:ariaExePath.FullName -Arguments $reviztoArgs -Description "Revizto download" -Wait

    if (-not (Test-Path -Path $script:reviztoMsiPath)) {
        throw "Revizto MSI was not downloaded to $($script:reviztoMsiPath)."
    }

    Write-Log -Message "Downloaded Revizto MSI package to $($script:reviztoMsiPath)" -Level "Success"
    Write-Log -Message "Installing Revizto silently. Log file: $($script:reviztoLogPath)" -Level "Info"

    $arguments = "/i `"$($script:reviztoMsiPath)`" /qn /norestart /l*v `"$($script:reviztoLogPath)`""
    Start-LoggedProcess -FilePath "msiexec.exe" -Arguments $arguments -Description "Revizto installer" -Wait

    Write-Log -Message "Revizto installation completed." -Level "Success"
    Complete-SetupStep revizto "MSI installer exited successfully"
}

function Download-And-Install-OutlookClassic {
    Write-Log -Message "This will download and launch the official Microsoft classic Outlook installer." -Level "Warning"
    if (-not (Confirm-Action -Message "Download and install classic Outlook from Microsoft?")) {
        return
    }

    Ensure-Directory -Path $script:appsPath
    if (Test-Path -LiteralPath $script:outlookClassicInstallerPath) {
        Remove-Item -LiteralPath $script:outlookClassicInstallerPath -Force
    }

    Write-Log -Message "Downloading the Microsoft classic Outlook installer." -Level "Info"
    Invoke-WebRequest -Uri $script:outlookClassicUrl -OutFile $script:outlookClassicInstallerPath -UseBasicParsing -ErrorAction Stop

    if (-not (Test-Path -LiteralPath $script:outlookClassicInstallerPath)) {
        throw "The classic Outlook installer was not downloaded."
    }

    $signature = Get-AuthenticodeSignature -LiteralPath $script:outlookClassicInstallerPath
    $signerName = if ($signature.SignerCertificate) { $signature.SignerCertificate.Subject } else { "No signer" }
    if ($signature.Status -ne [System.Management.Automation.SignatureStatus]::Valid -or $signerName -notmatch "Microsoft") {
        Remove-Item -LiteralPath $script:outlookClassicInstallerPath -Force -ErrorAction SilentlyContinue
        throw "The downloaded classic Outlook installer did not have a valid Microsoft signature and was removed. Signature status: $($signature.Status)."
    }
    Write-Log -Message "The classic Outlook installer has a valid Microsoft signature." -Level "Success"

    Start-LoggedProcess -FilePath $script:outlookClassicInstallerPath -Description "Microsoft classic Outlook installer"
    Write-Log -Message "The classic Outlook installer has been launched." -Level "Success"
}

function Install-AdobeReader {
    Write-Log -Message "This will download and install Adobe Acrobat Reader 32-bit." -Level "Warning"
    if (-not (Confirm-Action -Message "Install Adobe Acrobat Reader 32-bit?")) {
        return
    }

    if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
        throw "winget is not installed or not found in PATH."
    }

    Invoke-ConsoleCommand -FilePath "winget.exe" -Arguments "install -e --id Adobe.Acrobat.Reader.32-bit -h" -Description "Adobe Acrobat Reader installation"
    Complete-SetupStep adobe "winget returned success"
}

function Remove-HPBloatware {
    if (-not (Confirm-Action -Message "Proceed with removing HP bloatware?")) {
        return
    }

    $uninstallPackages = @(
        "AD2F1837.HPJumpStarts"
        "AD2F1837.HPPCHardwareDiagnosticsWindows"
        "AD2F1837.HPPowerManager"
        "AD2F1837.HPPrivacySettings"
        "AD2F1837.HPSupportAssistant"
        "AD2F1837.HPSureShieldAI"
        "AD2F1837.HPSystemInformation"
        "AD2F1837.HPQuickDrop"
        "AD2F1837.HPWorkWell"
        "AD2F1837.myHP"
        "AD2F1837.HPDesktopSupportUtilities"
        "AD2F1837.HPQuickTouch"
        "AD2F1837.HPEasyClean"
        "AD2F1837.HPSystemInformation"
    )

    $uninstallPrograms = @(
        "HP Client Security Manager"
        "HP Connection Optimizer"
        "HP Documentation"
        "HP MAC Address Manager"
        "HP Notifications"
        "HP Security Update Service"
        "HP System Default Settings"
        "HP Sure Click"
        "HP Sure Click Security Browser"
        "HP Sure Run"
        "HP Sure Recover"
        "HP Sure Sense"
        "HP Sure Sense Installer"
        "HP Wolf Security"
        "HP Wolf Security Application Support for Sure Sense"
        "HP Wolf Security Application Support for Windows"
    )

    $hpIdentifier = "AD2F1837"
    $installedPackages = Get-AppxPackage -AllUsers | Where-Object { ($uninstallPackages -contains $_.Name) -or ($_.Name -match "^$hpIdentifier") }
    $provisionedPackages = Get-AppxProvisionedPackage -Online | Where-Object { ($uninstallPackages -contains $_.DisplayName) -or ($_.DisplayName -match "^$hpIdentifier") }
    $installedPrograms = Get-Package | Where-Object { $uninstallPrograms -contains $_.Name }

    foreach ($provPackage in $provisionedPackages) {
        Write-Log -Message "Attempting to remove provisioned package: [$($provPackage.DisplayName)]" -Level "Info"
        try {
            Remove-AppxProvisionedPackage -PackageName $provPackage.PackageName -Online -ErrorAction Stop | Out-Null
            Write-Log -Message "Successfully removed provisioned package: [$($provPackage.DisplayName)]" -Level "Success"
        } catch {
            Write-Log -Message "Failed to remove provisioned package: [$($provPackage.DisplayName)]" -Level "Warning"
        }
    }

    foreach ($appxPackage in $installedPackages) {
        Write-Log -Message "Attempting to remove Appx package: [$($appxPackage.Name)]" -Level "Info"
        try {
            Remove-AppxPackage -Package $appxPackage.PackageFullName -AllUsers -ErrorAction Stop | Out-Null
            Write-Log -Message "Successfully removed Appx package: [$($appxPackage.Name)]" -Level "Success"
        } catch {
            Write-Log -Message "Failed to remove Appx package: [$($appxPackage.Name)]" -Level "Warning"
        }
    }

    foreach ($program in $installedPrograms) {
        Write-Log -Message "Attempting to uninstall: [$($program.Name)]" -Level "Info"
        try {
            $program | Uninstall-Package -AllVersions -Force -ErrorAction Stop | Out-Null
            Write-Log -Message "Successfully uninstalled: [$($program.Name)]" -Level "Success"
        } catch {
            Write-Log -Message "Failed to uninstall: [$($program.Name)]" -Level "Warning"
        }
    }

    foreach ($productCode in @(
        "{0E2E04B0-9EDD-11EB-B38C-10604B96B11E}",
        "{4DA839F0-72CF-11EC-B247-3863BB3CB5A8}"
    )) {
        try {
            Start-LoggedProcess -FilePath "msiexec.exe" -Arguments "/x `"$productCode`" /qn /norestart" -Description "HP Wolf Security uninstall" -Wait
        } catch {
            Write-Log -Message "Failed MSI uninstall for product $productCode. $($_.Exception.Message)" -Level "Warning"
        }
    }

    Write-Log -Message "HP bloatware removal process completed." -Level "Success"
}

function Install-AllPrinters {
    Write-Log -Message "Installing all printers via VBS script." -Level "Info"

    $vbsPaths = @(
        "\\RPI-AUS-FS01.rootprojects.local\RPI Admin Archive\Software\RP Files\Printers.vbs"
    )

    foreach ($path in $vbsPaths) {
        if (Test-Path $path) {
            Write-Log -Message "Found Printers.vbs at $path" -Level "Success"
            Start-LoggedProcess -FilePath "wscript.exe" -Arguments "`"$path`"" -Description "Printers.vbs" -Wait
            return
        }

        Write-Log -Message "Printers.vbs not found at $path" -Level "Warning"
    }

    throw "Printers.vbs script not found in any of the specified locations."
}

function Clean-TempFiles {
    Write-Log -Message "Cleaning temporary files." -Level "Info"
    foreach ($path in @("$env:TEMP\*", "C:\Windows\Temp\*")) {
        try {
            Remove-Item -Path $path -Recurse -Force -ErrorAction SilentlyContinue
            Write-Log -Message "Cleared: $path" -Level "Success"
        } catch {
            Write-Log -Message "Failed to clear: $path. $($_.Exception.Message)" -Level "Warning"
        }
    }
}

function Show-TextPrompt {
    param(
        [string]$Title,
        [string]$Prompt,
        [string]$DefaultValue = "",
        [switch]$AllowEmpty
    )

    Add-Type -AssemblyName Microsoft.VisualBasic
    $value = [Microsoft.VisualBasic.Interaction]::InputBox($Prompt, $Title, $DefaultValue).Trim()
    if (-not $AllowEmpty -and [string]::IsNullOrWhiteSpace($value)) {
        Write-Log -Message "$Title canceled or no value entered." -Level "Warning"
        return $null
    }
    return $value
}

function Ensure-ExchangeOnlineConnection {
    $existingConnection = $null
    if (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue) {
        $existingConnection = Get-ConnectionInformation -ErrorAction SilentlyContinue |
            Where-Object { $_.State -eq "Connected" } | Select-Object -First 1
    }
    if ($existingConnection) {
        Write-Log -Message "Reusing the existing Exchange Online connection." -Level "Success"
        return
    }

    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        if (-not (Confirm-Action -Message "The Exchange Online PowerShell module is required. Install it for the current user?")) {
            throw "Exchange Online PowerShell module is not installed."
        }
        Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
    }

    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Write-Log -Message "Exchange Online sign-in is required for this admin action." -Level "Info"
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
}

function Get-PrimaryCalendarIdentity {
    param([Parameter(Mandatory)][string]$Mailbox)

    $calendar = Get-MailboxFolderStatistics -Identity $Mailbox -FolderScope Calendar -ErrorAction Stop |
        Where-Object { $_.FolderType -eq "Calendar" } | Select-Object -First 1
    if (-not $calendar) {
        throw "The primary calendar folder could not be found for $Mailbox."
    }
    $folderPath = $calendar.FolderPath -replace "/", "\"
    return "${Mailbox}:$folderPath"
}

function Set-ExchangeCalendarAccess {
    Ensure-ExchangeOnlineConnection
    $mailbox = Show-TextPrompt -Title "Calendar owner" -Prompt "Enter the mailbox whose calendar will be shared:" 
    if (-not $mailbox) { return }
    $delegate = Show-TextPrompt -Title "Calendar viewer" -Prompt "Enter the user who needs access:" 
    if (-not $delegate) { return }
    $access = Show-TextPrompt -Title "Calendar permission" -Prompt "Enter an access level:`r`nAvailabilityOnly, LimitedDetails, Reviewer, Editor" -DefaultValue "Reviewer"
    if (-not $access) { return }
    $allowed = @("AvailabilityOnly", "LimitedDetails", "Reviewer", "Editor")
    $access = $allowed | Where-Object { $_ -ieq $access } | Select-Object -First 1
    if (-not $access) { throw "Invalid access level. Choose AvailabilityOnly, LimitedDetails, Reviewer, or Editor." }

    $identity = Get-PrimaryCalendarIdentity -Mailbox $mailbox
    $current = Get-MailboxFolderPermission -Identity $identity -User $delegate -ErrorAction SilentlyContinue
    if (-not (Confirm-Action -Message "Set $delegate to $access on $mailbox's primary calendar?")) { return }
    if ($current) {
        Set-MailboxFolderPermission -Identity $identity -User $delegate -AccessRights $access -ErrorAction Stop
    } else {
        Add-MailboxFolderPermission -Identity $identity -User $delegate -AccessRights $access -ErrorAction Stop
    }
    Write-Log -Message "Calendar access updated: $mailbox -> $delegate ($access)." -Level "Success"
}

function Set-ExchangeMailForwarding {
    Ensure-ExchangeOnlineConnection
    $mailbox = Show-TextPrompt -Title "Mailbox forwarding" -Prompt "Enter the mailbox to configure:"
    if (-not $mailbox) { return }
    $destination = Show-TextPrompt -Title "Forwarding destination" -Prompt "Enter the forwarding email address:"
    if (-not $destination) { return }
    $keepCopyAnswer = Show-TextPrompt -Title "Keep mailbox copy" -Prompt "Keep a copy in the original mailbox? Enter Yes or No:" -DefaultValue "Yes"
    if (-not $keepCopyAnswer) { return }
    if ($keepCopyAnswer -notmatch "^(?i:y|yes|n|no)$") { throw "Enter Yes or No for keeping a mailbox copy." }
    $keepCopy = $keepCopyAnswer -match "^(?i:y|yes)$"
    if (-not (Confirm-Action -Message "Forward mail from $mailbox to $destination. Keep original copy: $keepCopy")) { return }
    Set-Mailbox -Identity $mailbox -ForwardingSmtpAddress $destination -DeliverToMailboxAndForward $keepCopy -ErrorAction Stop
    Write-Log -Message "Forwarding enabled: $mailbox -> $destination. Keep copy: $keepCopy." -Level "Success"
}

function Clear-ExchangeMailForwarding {
    Ensure-ExchangeOnlineConnection
    $mailbox = Show-TextPrompt -Title "Remove forwarding" -Prompt "Enter the mailbox whose forwarding should be removed:"
    if (-not $mailbox) { return }
    if (-not (Confirm-Action -Message "Remove all administrator-configured forwarding from $mailbox?")) { return }
    Set-Mailbox -Identity $mailbox -ForwardingAddress $null -ForwardingSmtpAddress $null -DeliverToMailboxAndForward $false -ErrorAction Stop
    Write-Log -Message "Forwarding removed from $mailbox." -Level "Success"
}

function Set-ExchangeOutOfOffice {
    Ensure-ExchangeOnlineConnection
    $mailbox = Show-TextPrompt -Title "Out of Office" -Prompt "Enter the mailbox to configure:"
    if (-not $mailbox) { return }
    $internalMessage = Show-TextPrompt -Title "Internal reply" -Prompt "Enter the automatic reply for internal senders:"
    if (-not $internalMessage) { return }
    $externalMessage = Show-TextPrompt -Title "External reply" -Prompt "Enter the automatic reply for external senders:" -DefaultValue $internalMessage
    if (-not $externalMessage) { return }
    if (-not (Confirm-Action -Message "Enable Out of Office replies for $mailbox until manually disabled?")) { return }
    Set-MailboxAutoReplyConfiguration -Identity $mailbox -AutoReplyState Enabled -InternalMessage $internalMessage -ExternalMessage $externalMessage -ExternalAudience All -ErrorAction Stop
    Write-Log -Message "Out of Office enabled for $mailbox." -Level "Success"
}

function Disable-ExchangeOutOfOffice {
    Ensure-ExchangeOnlineConnection
    $mailbox = Show-TextPrompt -Title "Disable Out of Office" -Prompt "Enter the mailbox to update:"
    if (-not $mailbox) { return }
    if (-not (Confirm-Action -Message "Disable Out of Office replies for $mailbox?")) { return }
    Set-MailboxAutoReplyConfiguration -Identity $mailbox -AutoReplyState Disabled -ErrorAction Stop
    Write-Log -Message "Out of Office disabled for $mailbox." -Level "Success"
}

function Set-StatusValue {
    param([string]$Name, [string]$Value, [ValidateSet("Good", "Warning", "Bad", "Neutral")][string]$State = "Neutral")
    if (-not $script:statusValueLabels.ContainsKey($Name)) { return }
    $label = $script:statusValueLabels[$Name]
    $label.Text = $Value
    $label.ForeColor = switch ($State) {
        "Good" { [System.Drawing.Color]::ForestGreen }
        "Warning" { [System.Drawing.Color]::DarkOrange }
        "Bad" { [System.Drawing.Color]::Firebrick }
        default { [System.Drawing.Color]::DimGray }
    }
}

function Update-DeviceStatus {
    Write-Log -Message "Refreshing device status." -Level "Info"

    Set-Status -Message "Checking status: BitLocker"
    try {
        $bitLocker = Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction Stop
        $protected = $bitLocker.ProtectionStatus -eq "On"
        Set-StatusValue "BitLocker" "$($bitLocker.VolumeStatus) / Protection $($bitLocker.ProtectionStatus)" $(if ($protected) { "Good" } else { "Warning" })
    } catch { Set-StatusValue "BitLocker" "Unavailable: $($_.Exception.Message)" "Warning" }

    Set-Status -Message "Checking status: Windows activation"
    try {
        $license = Get-CimInstance SoftwareLicensingProduct -Filter "Name like 'Windows%' and PartialProductKey is not null" |
            Sort-Object LicenseStatus -Descending | Select-Object -First 1
        $activated = $license.LicenseStatus -eq 1
        Set-StatusValue "Activation" $(if ($activated) { "Activated" } else { "Not activated (status $($license.LicenseStatus))" }) $(if ($activated) { "Good" } else { "Bad" })
    } catch { Set-StatusValue "Activation" "Unavailable" "Warning" }

    Set-Status -Message "Checking status: Domain"
    try {
        $computer = Get-CimInstance Win32_ComputerSystem
        Set-StatusValue "Domain" $(if ($computer.PartOfDomain) { "Joined: $($computer.Domain)" } else { "Not domain joined" }) $(if ($computer.PartOfDomain) { "Good" } else { "Warning" })
    } catch { Set-StatusValue "Domain" "Unavailable" "Warning" }

    Set-Status -Message "Checking status: Microsoft Entra"
    try {
        $dsreg = (& dsregcmd.exe /status 2>&1 | Out-String)
        $entraJoined = $dsreg -match "AzureAdJoined\s*:\s*YES"
        Set-StatusValue "Entra" $(if ($entraJoined) { "Microsoft Entra joined" } else { "Not Microsoft Entra joined" }) $(if ($entraJoined) { "Good" } else { "Warning" })
    } catch { Set-StatusValue "Entra" "Unavailable" "Warning" }

    Set-Status -Message "Checking status: Intune"
    try {
        $enrollments = Get-ChildItem "HKLM:\SOFTWARE\Microsoft\Enrollments" -ErrorAction Stop | Where-Object {
            (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).ProviderID -eq "MS DM Server"
        }
        Set-StatusValue "Intune" $(if ($enrollments) { "MDM enrollment found" } else { "No Intune MDM enrollment found" }) $(if ($enrollments) { "Good" } else { "Warning" })
    } catch { Set-StatusValue "Intune" "Unavailable" "Warning" }

    Set-Status -Message "Checking status: Windows Update"
    try {
        $rebootRequired = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired") -or
            (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending")
        $lastUpdate = Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 1
        $updateText = if ($lastUpdate) { "Last installed: $($lastUpdate.HotFixID) on $($lastUpdate.InstalledOn.ToString('yyyy-MM-dd'))" } else { "No update history found" }
        if ($rebootRequired) { $updateText += " / Restart required" }
        Set-StatusValue "Windows Update" $updateText $(if ($rebootRequired) { "Warning" } else { "Good" })
    } catch { Set-StatusValue "Windows Update" "Unavailable" "Warning" }
    Write-Log -Message "Device status refreshed." -Level "Success"
}

function Show-WifiManager {
    # Uses English netsh output; no external modules are required.
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = 'Wi-Fi Manager'
    $dialog.StartPosition = 'CenterParent'
    $dialog.ClientSize = New-Object System.Drawing.Size(680, 480)
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false
    $dialog.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $dialog.BackColor = [System.Drawing.Color]::WhiteSmoke

    function Add-WifiControl($type, $text, $x, $y, $w, $h) {
        $control = New-Object "System.Windows.Forms.$type"
        $control.Text = $text
        $control.SetBounds($x, $y, $w, $h)
        $dialog.Controls.Add($control)
        return $control
    }
    function Invoke-Wlan([string[]]$Command) {
        $output = & netsh.exe wlan @Command 2>&1 | Out-String
        if ($LASTEXITCODE -ne 0) { throw $output.Trim() }
        return $output
    }
    $null = Add-WifiControl Label 'Wireless adapter:' 12 15 140 25
    $adapter = Add-WifiControl ComboBox '' 150 12 350 28
    $adapter.DropDownStyle = 'DropDownList'
    $scan = Add-WifiControl Button 'Scan / Refresh' 510 10 155 32
    $list = Add-WifiControl ListView '' 12 52 653 235
    $list.View = 'Details'
    $list.FullRowSelect = $true
    $list.MultiSelect = $false
    $list.HideSelection = $false
    $list.GridLines = $true
    $null = $list.Columns.Add('Network (SSID)', 280)
    $null = $list.Columns.Add('Signal', 80)
    $null = $list.Columns.Add('Authentication', 165)
    $null = $list.Columns.Add('Encryption', 105)
    $null = Add-WifiControl Label 'Password:' 12 304 100 25
    $password = Add-WifiControl TextBox '' 115 300 380 28
    $password.UseSystemPasswordChar = $true
    $show = Add-WifiControl CheckBox 'Show password' 505 300 160 28
    $auto = Add-WifiControl CheckBox 'Connect automatically' 115 334 250 28
    $auto.Checked = $true
    $saved = Add-WifiControl CheckBox 'Use saved profile' 365 334 260 28
    $connect = Add-WifiControl Button 'Connect' 12 378 150 35
    $disconnect = Add-WifiControl Button 'Disconnect' 172 378 150 35
    $close = Add-WifiControl Button 'Close' 515 378 150 35
    $status = Add-WifiControl Label 'Ready' 12 425 653 48
    $connect.BackColor = [System.Drawing.Color]::FromArgb(34,93,138)
    $connect.ForeColor = [System.Drawing.Color]::White
    $connect.FlatStyle = 'Flat'
    $show.Add_CheckedChanged({ $password.UseSystemPasswordChar = -not $show.Checked })
    $saved.Add_CheckedChanged({ $password.Enabled = -not $saved.Checked; $auto.Enabled = -not $saved.Checked })
    $close.Add_Click({ $dialog.Close() })

    function Update-WifiList {
        $list.Items.Clear()
        $status.Text = 'Scanning available networks...'
        $dialog.Refresh()
        $previous = [string]$adapter.SelectedItem
        $interfaces = Invoke-Wlan -Command @('show','interfaces')
        $names = @([regex]::Matches($interfaces, '(?m)^\s*Name\s*:\s*(.+?)\s*$') | ForEach-Object { $_.Groups[1].Value.Trim() })
        $adapter.Items.Clear()
        foreach ($name in $names) { $null = $adapter.Items.Add($name) }
        if (-not $names.Count) { throw 'No wireless adapter detected. Check WLAN AutoConfig, adapter state and Windows location permissions.' }
        if ($names -contains $previous) { $adapter.SelectedItem = $previous } else { $adapter.SelectedIndex = 0 }
        $raw = Invoke-Wlan -Command @('show','networks','mode=bssid',"interface=$($adapter.SelectedItem)")
        $networks = @()
        $entry = $null
        foreach ($line in ($raw -split '\r?\n')) {
            if ($line -match '^\s*SSID\s+\d+\s*:\s?(.*)$') {
                $entry = [pscustomobject]@{ SSID=$Matches[1]; Signal=0; Auth=''; Encryption=''; Interface=[string]$adapter.SelectedItem }
                if ($entry.SSID) { $networks += $entry }
            } elseif ($entry -and $line -match '^\s*Authentication\s*:\s*(.*)$') { $entry.Auth = $Matches[1].Trim() }
            elseif ($entry -and $line -match '^\s*Encryption\s*:\s*(.*)$') { $entry.Encryption = $Matches[1].Trim() }
            elseif ($entry -and $line -match '^\s*Signal\s*:\s*(\d+)%') { $entry.Signal = [Math]::Max($entry.Signal, [int]$Matches[1]) }
        }
        foreach ($network in ($networks | Sort-Object Signal -Descending)) {
            $item = New-Object System.Windows.Forms.ListViewItem($network.SSID)
            $null = $item.SubItems.Add("$($network.Signal)%")
            $null = $item.SubItems.Add($network.Auth)
            $null = $item.SubItems.Add($network.Encryption)
            $item.Tag = $network
            $null = $list.Items.Add($item)
        }
        $status.Text = "$($list.Items.Count) network(s) found. Select an adapter and refresh to scan it."
        Write-Log -Message "Wi-Fi scan found $($list.Items.Count) network(s)."
    }
    $scan.Add_Click({
        try { Update-WifiList } catch { $status.Text = $_.Exception.Message; Write-Log -Message 'Wi-Fi scan failed.' -Level Warning }
    })
    $dialog.Add_Shown({
        try { Update-WifiList } catch { $status.Text = $_.Exception.Message }
    })
    $connect.Add_Click({
        $path = $null
        try {
            if ($list.SelectedItems.Count -ne 1) { throw 'Select a Wi-Fi network first.' }
            $network = $list.SelectedItems[0].Tag
            $ssid = $network.SSID
            $iface = [string]$adapter.SelectedItem
            if (-not $iface) { throw 'Select a wireless adapter.' }
            if ($network.Interface -ne $iface) { throw 'Refresh the network list for the selected adapter first.' }
            if ([System.Windows.Forms.MessageBox]::Show($dialog, "Connect to '$ssid'? This may interrupt remote access.", 'Confirm Wi-Fi connection', 'YesNo', 'Warning') -ne 'Yes') { return }
            $status.Text = "Connecting to $ssid..."
            $dialog.Refresh()
            if (-not $saved.Checked) {
                $auth = ''; $enc = ''; $key = ''
                if ($network.Auth -eq 'Open' -and $network.Encryption -eq 'None') {
                    $auth = 'open'; $enc = 'none'
                } elseif ($network.Auth -eq 'WPA2-Personal' -and $network.Encryption -in @('CCMP','AES')) {
                    $auth = 'WPA2PSK'; $enc = 'AES'
                    if ($password.Text.Length -lt 8 -or $password.Text.Length -gt 63) { throw 'Enter a WPA2 password of 8 to 63 characters.' }
                    $escapedKey = [System.Security.SecurityElement]::Escape($password.Text)
                    $key = "<sharedKey><keyType>passPhrase</keyType><protected>false</protected><keyMaterial>$escapedKey</keyMaterial></sharedKey>"
                } else { throw 'New profiles support open and WPA2-Personal (AES) networks only. Use a saved profile or Windows Wi-Fi settings for other security types.' }
                $escapedSsid = [System.Security.SecurityElement]::Escape($ssid)
                $mode = if ($auto.Checked) { 'auto' } else { 'manual' }
                $hex = [BitConverter]::ToString([Text.Encoding]::UTF8.GetBytes($ssid)).Replace('-','')
                $xml = @"
<?xml version="1.0"?>
<WLANProfile xmlns="http://www.microsoft.com/networking/WLAN/profile/v1">
<name>$escapedSsid</name><SSIDConfig><SSID><hex>$hex</hex><name>$escapedSsid</name></SSID></SSIDConfig>
<connectionType>ESS</connectionType><connectionMode>$mode</connectionMode>
<MSM><security><authEncryption><authentication>$auth</authentication><encryption>$enc</encryption><useOneX>false</useOneX></authEncryption>$key</security></MSM>
</WLANProfile>
"@
                $path = Join-Path ([IO.Path]::GetTempPath()) ("wifi-" + [guid]::NewGuid().ToString() + '.xml')
                [IO.File]::WriteAllText($path, $xml, (New-Object System.Text.UTF8Encoding($false)))
                $result = Invoke-Wlan -Command @('add','profile',"filename=$path", "interface=$iface",'user=all')
                Remove-Item -LiteralPath $path -Force -ErrorAction Stop
                $path = $null
                $password.Clear()
            }
            $null = Invoke-Wlan -Command @('connect',"name=$ssid", "ssid=$ssid", "interface=$iface")
            $connected = $false
            for ($i=0; $i -lt 15; $i++) {
                Start-Sleep -Seconds 1
                $output = Invoke-Wlan -Command @('show','interfaces')
                foreach ($block in ([regex]::Split($output, '(?m)(?=^\s*Name\s*:)'))) {
                    if ($block -match ('(?m)^\s*Name\s*:\s*' + [regex]::Escape($iface) + '\s*$') -and $block -match '(?m)^\s*State\s*:\s*connected\s*$' -and $block -match ('(?m)^\s*SSID\s*:\s*' + [regex]::Escape($ssid) + '\s*$')) { $connected = $true; break }
                }
                if ($connected) { break }
            }
            if (-not $connected) { throw 'Connection was not confirmed within 15 seconds. Check the password, profile or signal.' }
            $status.Text = "Connected to $ssid"
            Write-Log -Message "Wi-Fi connected to $ssid." -Level Success
            Complete-SetupStep wifi "Wi-Fi connection verified"
        } catch {
            $status.Text = $_.Exception.Message
            Write-Log -Message 'Wi-Fi connection failed or could not be verified.' -Level Warning
        } finally {
            if ($path) { Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue }
            $password.Clear()
        }
    })
    $disconnect.Add_Click({
        try {
            if (-not $adapter.SelectedItem) { throw 'Select a wireless adapter first.' }
            if ([System.Windows.Forms.MessageBox]::Show($dialog, 'Disconnect Wi-Fi? This may interrupt remote access.', 'Confirm disconnect', 'YesNo', 'Warning') -ne 'Yes') { return }
            $null = Invoke-Wlan -Command @('disconnect',"interface=$($adapter.SelectedItem)")
            $status.Text = 'Disconnect requested.'
            Write-Log -Message 'Wi-Fi disconnect requested.'
        } catch { $status.Text = $_.Exception.Message }
    })
    try { [void]$dialog.ShowDialog($script:mainForm) } finally { $password.Clear(); $dialog.Dispose() }
}

function Update-OfficeDeploymentTool {
    param([string]$Destination = '\\10.60.80.4\Software\RP Files\Office')
    $ErrorActionPreference = 'Stop'
    $temp = Join-Path $env:TEMP ('ODT-' + [guid]::NewGuid())
    New-Item -ItemType Directory -Path $temp | Out-Null
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $page = Invoke-WebRequest -Uri 'https://www.microsoft.com/en-us/download/confirmation.aspx?id=49117' -UseBasicParsing
        $url = [regex]::Match($page.Content, 'https://download\.microsoft\.com/[^"\s<>]+/officedeploymenttool_[^"\s<>]+\.exe', 'IgnoreCase').Value
        if (-not $url) { throw 'Microsoft ODT download URL not found on the official confirmation page.' }
        $exe = Join-Path $temp 'odt.exe'
        Invoke-WebRequest -Uri $url -OutFile $exe -UseBasicParsing
        $sig = Get-AuthenticodeSignature -LiteralPath $exe
        if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft Corporation') { throw 'ODT signature validation failed.' }
        $p = Start-Process $exe -ArgumentList "/quiet /extract:`"$temp`"" -Wait -PassThru
        if ($p.ExitCode -ne 0) { throw "ODT extraction failed: $($p.ExitCode)" }
        $setup = Join-Path $temp 'setup.exe'
        $sig = Get-AuthenticodeSignature -LiteralPath $setup
        if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft Corporation') { throw 'Extracted setup.exe signature validation failed.' }
        New-Item -ItemType Directory -Path $Destination -Force | Out-Null
        Copy-Item -LiteralPath $setup -Destination (Join-Path $Destination 'setup.exe') -Force
        Copy-Item -LiteralPath $exe -Destination (Join-Path $Destination ([IO.Path]::GetFileName($url))) -Force
        Write-Output "ODT updated in $Destination"
    } finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}

$script:setupStatePath = 'C:\apps\setup-progress.json'
$script:setupState = @{}
$script:setupButtons = @{}
$script:officeShare = '\\10.60.80.4\Software\RP Files\Office'
function Save-SetupState {
    Ensure-Directory -Path $script:appsPath
    $tmp = "$($script:setupStatePath).$([guid]::NewGuid()).tmp"
    try {
        $script:setupState | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $tmp -Encoding UTF8 -ErrorAction Stop
        if (Test-Path -LiteralPath $script:setupStatePath) { [IO.File]::Replace($tmp,$script:setupStatePath,($tmp + ".bak")); Remove-Item -LiteralPath ($tmp + ".bak") -Force -ErrorAction SilentlyContinue }
        else { [IO.File]::Move($tmp,$script:setupStatePath) }
    } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
}
function Refresh-SetupButtons {
    foreach ($id in $script:setupButtons.Keys) {
        $b = $script:setupButtons[$id]
        $done = $script:setupState.ContainsKey($id) -and $script:setupState[$id].Completed
        $b.Text = $(if ($done) { '[Done] ' } else { '[ ] ' }) + [string]$b.Tag
        $b.BackColor = if ($done) { [Drawing.Color]::ForestGreen } else { [Drawing.Color]::FromArgb(34,93,138) }
    }
}
function Initialize-SetupState {
    if (Test-Path -LiteralPath $script:setupStatePath) {
        $obj = Get-Content -LiteralPath $script:setupStatePath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        foreach ($prop in $obj.PSObject.Properties) { $script:setupState[$prop.Name] = $prop.Value }
    } else { Save-SetupState }
    Refresh-SetupButtons
}
function Update-SetupDetectedState {
    try { if ((Get-RepairEntraState).EntraJoined) { if (-not $script:setupState.ContainsKey('entra')) { Complete-SetupStep entra 'Entra join detected' }; if (-not $script:setupState.ContainsKey('entra-verify')) { Complete-SetupStep 'entra-verify' 'Entra join detected' } } } catch { Write-Log 'Entra status could not be detected.' -Level Warning }
    try { $serial=(Get-CimInstance Win32_BIOS -ErrorAction Stop).SerialNumber; if ($env:COMPUTERNAME -eq "RPI-$serial" -and -not $script:setupState.ContainsKey('rename')) { Complete-SetupStep rename 'Current hostname verified' } } catch { }
    try { $cs=Get-CimInstance Win32_ComputerSystem -ErrorAction Stop; if ($cs.PartOfDomain -and $cs.Domain -eq 'rootprojects.local' -and -not $script:setupState.ContainsKey('domain')) { Complete-SetupStep domain 'Domain membership verified' } } catch { }
    try { if ((Get-PrinterDriver -Name 'TOSHIBA Universal Printer 2' -ErrorAction Stop) -and -not $script:setupState.ContainsKey('toshiba')) { Complete-SetupStep toshiba 'Driver verified' } } catch { }
}
function Complete-SetupStep([string]$Id, [string]$Evidence = 'Technician confirmed') {
    $script:setupState[$Id] = @{ Completed=$true; CompletedAt=(Get-Date).ToString('o'); Evidence=$Evidence }
    Save-SetupState
    Refresh-SetupButtons
}
function New-SetupButton {
    param([string]$Id,[string]$Text,[scriptblock]$Action,[switch]$Manual)
    $handler = {
        param($sender,$eventArgs)
        $step = $sender.AccessibleName
        $data = $script:setupActions[$step]
        try {
            $ErrorActionPreference = 'Stop'
            $sender.Enabled = $false
            Write-Log -Message ("Starting setup action: " + $sender.Tag)
            & $data.Action
            if ($data.Manual -and [Windows.Forms.MessageBox]::Show($script:mainForm,'Has this step actually completed successfully? Select No if cancelled, pending or unsuccessful.','Confirm completion','YesNo','Question') -eq 'Yes') { Complete-SetupStep $step }
        } catch { Write-Log -Message $_.Exception.Message -Level Error; Show-ErrorDialog -Title $sender.Text -Message $_.Exception.Message }
        finally { $sender.Enabled = $true }
    }
    $script:setupActions[$Id] = @{Action=$Action;Manual=[bool]$Manual}
    $b = New-ActionButton -Text $Text -OnClick $handler
    $b.Tag = $Text; $b.AccessibleName = $Id
    $script:setupButtons[$Id] = $b
    return $b
}
$script:setupActions = @{}
function Install-ToshibaUniversal2 {
    if (-not [Environment]::Is64BitOperatingSystem -or $env:PROCESSOR_ARCHITECTURE -ne 'AMD64') { throw 'This driver workflow requires x64 Windows and x64 PowerShell.' }
    if (-not (Confirm-Action 'Install Toshiba Universal Printer 2 x64 driver? Review vendor terms if prompted.')) { return }
    $dir = Join-Path $script:appsPath ('Toshiba-' + [guid]::NewGuid())
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $zip = Join-Path $dir 'driver.zip'
    $url = 'https://www.toshiba-business.com.au/DriverDownload.ashx?d=%7B59B44DA3-6E4D-4593-8CE2-110135BCE915%7D'
    try {
        Invoke-WebRequest -Uri $url -OutFile $zip -UseBasicParsing -ErrorAction Stop
        Expand-Archive -LiteralPath $zip -DestinationPath (Join-Path $dir 'Extracted') -ErrorAction Stop
    } catch {
        Write-Log 'Toshiba download requires manual acceptance or did not return a ZIP.' -Level Warning
        Start-Process 'https://www.toshiba-business.com.au/support/drivers/details?Term=e-STUDIO2000AC'
        $picker = New-Object Windows.Forms.OpenFileDialog
        $picker.Filter = 'Toshiba driver ZIP (*.zip)|*.zip'
        $picker.Title = 'Download Universal 2 Windows 11 64-bit from Toshiba, then select ZIP'
        try { if ($picker.ShowDialog($script:mainForm) -ne 'OK') { return }; Expand-Archive -LiteralPath $picker.FileName -DestinationPath (Join-Path $dir 'Extracted') -Force -ErrorAction Stop } finally { $picker.Dispose() }
    }
    $infs = @(Get-ChildItem (Join-Path $dir 'Extracted') -Recurse -Filter '*.inf' | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw) -match 'TOSHIBA Universal Printer 2' -and (Get-Content -LiteralPath $_.FullName -Raw) -match 'NTamd64' })
    if (-not $infs) { throw 'No matching x64 Toshiba Universal Printer 2 INF found.' }
    foreach ($inf in $infs) {
        $out = & pnputil.exe /add-driver $inf.FullName 2>&1
        $code = $LASTEXITCODE
        Write-TextBlock ($out | Out-String)
        if ($code -ne 0 -and $code -ne 3010) { throw "Driver staging failed: $code" }
    }
    Add-PrinterDriver -Name 'TOSHIBA Universal Printer 2' -ErrorAction Stop
    if (-not (Get-PrinterDriver -Name 'TOSHIBA Universal Printer 2' -ErrorAction Stop)) { throw 'Driver registration not verified.' }
    Complete-SetupStep 'toshiba' 'Print driver registration verified'
    Write-Log 'Toshiba Universal Printer 2 registered.' -Level Success
}
function Show-OfficeDeployment {
    $f = New-Object Windows.Forms.Form
    $f.Text = 'Microsoft 365 Office Deployment Tool'; $f.ClientSize = New-Object Drawing.Size(600,680); $f.StartPosition='CenterParent'; $f.AutoScroll=$true
    $f.Font = New-Object Drawing.Font('Segoe UI',10)
    function Add-OdtControl($type,$text,$x,$y,$w,$h) {
        $c = New-Object "System.Windows.Forms.$type"; $c.Text=$text; $c.SetBounds($x,$y,$w,$h); $f.Controls.Add($c); return $c
    }
    $null=Add-OdtControl Label 'Edition / licence' 15 12 170 24
    $product=Add-OdtControl ComboBox '' 190 12 390 28; $product.DropDownStyle='DropDownList'; $product.Items.AddRange(@('Microsoft 365 Apps for enterprise','Microsoft 365 Apps for business')); $product.SelectedIndex=0
    $null=Add-OdtControl Label 'Architecture' 15 48 170 24
    $arch=Add-OdtControl ComboBox '' 190 48 390 28; $arch.DropDownStyle='DropDownList'; $arch.Items.AddRange(@('64','32')); $arch.SelectedIndex=0
    $null=Add-OdtControl Label 'Update channel' 15 84 170 24
    $channel=Add-OdtControl ComboBox '' 190 84 390 28; $channel.DropDownStyle='DropDownList'; $channel.Items.AddRange(@('MonthlyEnterprise','Current','SemiAnnual')); $channel.SelectedIndex=0
    $null=Add-OdtControl Label 'Language' 15 120 170 24
    $lang=Add-OdtControl ComboBox '' 190 120 390 28; $lang.DropDownStyle='DropDownList'; $lang.Items.AddRange(@('en-us','en-gb','MatchOS')); $lang.SelectedIndex=0
    $null=Add-OdtControl Label 'Applications to include' 15 160 560 25
    $apps=Add-OdtControl CheckedListBox '' 15 188 570 164; $apps.CheckOnClick=$true; $apps.MultiColumn=$true; $apps.ColumnWidth=260
    foreach ($a in @('Word','Excel','PowerPoint','Outlook','OneNote','Access','Teams','OneDrive','Publisher','Lync','OutlookForWindows')) { [void]$apps.Items.Add($a,($a -in @('Word','Excel','PowerPoint','Outlook','OneNote','Teams','OneDrive'))) }
    $null=Add-OdtControl Label 'Source / cache location' 15 360 560 24
    $source=Add-OdtControl TextBox $script:officeShare 15 385 570 28
    $cdn=Add-OdtControl CheckBox 'Install directly from Microsoft CDN instead of cache' 15 418 570 26
    $silent=Add-OdtControl CheckBox 'Silent installation (accept Office EULA)' 15 448 570 26; $silent.Checked=$true
    $shared=Add-OdtControl CheckBox 'Shared computer activation (requires eligible licence)' 15 478 570 26
    $download=Add-OdtControl Button 'Download Office files' 15 515 180 38
    $install=Add-OdtControl Button 'Install Office' 205 515 180 38
    $both=Add-OdtControl Button 'Download + install' 395 515 190 38
    $update=Add-OdtControl Button 'Update ODT on share' 15 565 180 35
    $status=Add-OdtControl Label 'Ready. Existing Office applications may be changed.' 15 608 570 38
    if ($script:setupState.ContainsKey('office-download')) { $download.Text='Download again [Done]' }
    $run = {
        param($sender,$eventArgs)
        try {
            $ErrorActionPreference='Stop'
            foreach ($b in @($download,$install,$both,$update)) { $b.Enabled=$false }
            $f.Refresh()
            if ($sender -eq $update) { Update-OfficeDeploymentTool -Destination $script:officeShare | ForEach-Object { Write-Log $_ }; $status.Text='ODT updated.'; return }
            $mode = if ($sender -eq $download) {'Download'} elseif ($sender -eq $both) {'Both'} else {'Install'}
            if ($apps.CheckedItems.Count -eq 0) { throw 'Select at least one application.' }
            if ($mode -ne 'Install' -and $lang.Text -eq 'MatchOS') { throw 'Select an explicit language for offline downloads.' }
            if ($mode -ne 'Install' -and $cdn.Checked) { throw 'Uncheck CDN-only to download to a cache.' }
            if ($mode -ne 'Download' -and [Windows.Forms.MessageBox]::Show($f,'Apply Office configuration? Excluded apps may be removed from existing Office installations. Close Office apps first.','Confirm installation','YesNo','Warning') -ne 'Yes') { return }
            $setup=Join-Path $script:officeShare 'setup.exe'
            if (-not (Test-Path -LiteralPath $setup)) { throw 'ODT setup.exe not found on the share. Run Update ODT on share first.' }
            $sig=Get-AuthenticodeSignature -LiteralPath $setup
            if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft Corporation') { throw 'ODT setup.exe signature validation failed.' }
            if ($cdn.Checked) { $localOdt=Join-Path $script:appsPath 'ODT-CDN'; New-Item -ItemType Directory -Path $localOdt -Force | Out-Null; $localSetup=Join-Path $localOdt 'setup.exe'; Copy-Item -LiteralPath $setup -Destination $localSetup -Force; $setup=$localSetup }
            $pidValue=if ($product.SelectedIndex -eq 0) {'O365ProPlusRetail'} else {'O365BusinessRetail'}
            $xml=New-Object Xml.XmlDocument; $root=$xml.CreateElement('Configuration'); [void]$xml.AppendChild($root)
            $add=$xml.CreateElement('Add'); [void]$root.AppendChild($add); $add.SetAttribute('OfficeClientEdition',$arch.Text); $add.SetAttribute('Channel',$channel.Text)
            if (-not $cdn.Checked) { if (-not $source.Text.Trim()) { throw 'Enter a cache path.' }; $add.SetAttribute('SourcePath',$source.Text.Trim()); if ($mode -ne 'Install') { New-Item -ItemType Directory -Path $source.Text.Trim() -Force | Out-Null } }
            $prod=$xml.CreateElement('Product'); $prod.SetAttribute('ID',$pidValue); [void]$add.AppendChild($prod)
            $language=$xml.CreateElement('Language'); $language.SetAttribute('ID',$lang.Text); if ($lang.Text -eq 'MatchOS') { $language.SetAttribute('Fallback','en-us') }; [void]$prod.AppendChild($language)
            foreach ($a in $apps.Items) { if ($a -notin $apps.CheckedItems) { $ex=$xml.CreateElement('ExcludeApp'); $ex.SetAttribute('ID',$(if ($a -eq 'OneDrive') {'Groove'} else {$a})); [void]$prod.AppendChild($ex) } }
            $display=$xml.CreateElement('Display'); $display.SetAttribute('Level',$(if($silent.Checked){'None'}else{'Full'})); $display.SetAttribute('AcceptEULA',$(if($silent.Checked){'TRUE'}else{'FALSE'})); [void]$root.AppendChild($display)
            $prop=$xml.CreateElement('Property'); $prop.SetAttribute('Name','SharedComputerLicensing'); $prop.SetAttribute('Value',$(if($shared.Checked){'1'}else{'0'})); [void]$root.AppendChild($prop)
            Ensure-Directory $script:appsPath; $config=Join-Path $script:appsPath ('Office-' + [guid]::NewGuid() + '.xml'); $xml.Save($config)
            if ($mode -in @('Download','Both')) { $status.Text='Downloading Office content...'; $f.Refresh(); Start-LoggedProcess -FilePath $setup -Arguments "/download `"$config`"" -Description 'ODT download' -Wait; Complete-SetupStep 'office-download' 'ODT download returned success'; $download.Text='Download again [Done]' }
            if ($mode -in @('Install','Both')) { $status.Text='Installing Office...'; $f.Refresh(); Start-LoggedProcess -FilePath $setup -Arguments "/configure `"$config`"" -Description 'ODT configure' -Wait; $c2r=Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop; if (($c2r.ProductReleaseIds -split ',') -notcontains $pidValue) { throw 'Office product registration could not be verified.' }; Complete-SetupStep 'office' 'ODT successful; product registered' }
             $status.Text='Completed successfully. Configuration saved in C:\apps.'
        } catch { $status.Text=$_.Exception.Message; Write-Log $_.Exception.Message -Level Error; [void][Windows.Forms.MessageBox]::Show($f,$_.Exception.Message,'Office deployment error') }
        finally { foreach ($b in @($download,$install,$both,$update)) { $b.Enabled=$true } }
    }
    foreach ($b in @($download,$install,$both,$update)) { $b.Add_Click($run) }
    try { [void]$f.ShowDialog($script:mainForm) } finally { $f.Dispose() }
}

function New-ActionButton {
    param(
        [string]$Text,
        [scriptblock]$OnClick
    )

    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Text
    $button.Width = 330
    $button.Height = 38
    $button.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
    $button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $button.BackColor = [System.Drawing.Color]::FromArgb(34, 93, 138)
    $button.ForeColor = [System.Drawing.Color]::White
    $button.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10)
    $button.Cursor = [System.Windows.Forms.Cursors]::Hand
    $button.Add_Click($OnClick)
    $script:actionButtons.Add($button)
    return $button
}

function New-SectionLabel {
    param(
        [string]$Text
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.AutoSize = $true
    $label.Margin = New-Object System.Windows.Forms.Padding(0, 12, 0, 8)
    $label.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 11)
    $label.ForeColor = [System.Drawing.Color]::FromArgb(32, 32, 32)
    return $label
}

function New-TabFlowPanel {
    $panel = New-Object System.Windows.Forms.FlowLayoutPanel
    $panel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $panel.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $panel.WrapContents = $false
    $panel.AutoScroll = $true
    $panel.Padding = New-Object System.Windows.Forms.Padding(18, 12, 18, 12)
    $panel.BackColor = [System.Drawing.Color]::WhiteSmoke
    return $panel
}

$script:mainForm = New-Object System.Windows.Forms.Form
$script:mainForm.Text = "RPI Repair Menu - GUI"
$script:mainForm.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$script:mainForm.Size = New-Object System.Drawing.Size(1220, 760)
$script:mainForm.MinimumSize = New-Object System.Drawing.Size(1040, 640)
$script:mainForm.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)

$headerPanel = New-Object System.Windows.Forms.Panel
$headerPanel.Dock = [System.Windows.Forms.DockStyle]::Top
$headerPanel.Height = 78
$headerPanel.BackColor = [System.Drawing.Color]::FromArgb(23, 41, 64)

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = "RPI Repair Menu"
$titleLabel.ForeColor = [System.Drawing.Color]::White
$titleLabel.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 18)
$titleLabel.AutoSize = $true
$titleLabel.Location = New-Object System.Drawing.Point(18, 14)

$subtitleLabel = New-Object System.Windows.Forms.Label
$subtitleLabel.Text = "Windows repair, provisioning and Microsoft 365 administration tools."
$subtitleLabel.ForeColor = [System.Drawing.Color]::LightSteelBlue
$subtitleLabel.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$subtitleLabel.AutoSize = $true
$subtitleLabel.Location = New-Object System.Drawing.Point(20, 46)

$headerPanel.Controls.Add($titleLabel)
$headerPanel.Controls.Add($subtitleLabel)

$searchPanel = New-Object System.Windows.Forms.Panel
$searchPanel.Dock = [System.Windows.Forms.DockStyle]::Top
$searchPanel.Height = 48
$searchPanel.Padding = New-Object System.Windows.Forms.Padding(18, 9, 18, 7)
$searchPanel.BackColor = [System.Drawing.Color]::FromArgb(232, 236, 242)

$searchLabel = New-Object System.Windows.Forms.Label
$searchLabel.Text = "Search actions:"
$searchLabel.AutoSize = $true
$searchLabel.Location = New-Object System.Drawing.Point(18, 15)
$searchLabel.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10)

$searchBox = New-Object System.Windows.Forms.TextBox
$searchBox.Location = New-Object System.Drawing.Point(125, 11)
$searchBox.Width = 510
$searchBox.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$searchBox.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right -bor [System.Windows.Forms.AnchorStyles]::Top

$searchPanel.Controls.Add($searchLabel)
$searchPanel.Controls.Add($searchBox)

$splitContainer = New-Object System.Windows.Forms.SplitContainer
$splitContainer.Dock = [System.Windows.Forms.DockStyle]::Fill
$splitContainer.SplitterDistance = 690
$splitContainer.BackColor = [System.Drawing.Color]::FromArgb(220, 224, 230)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = [System.Windows.Forms.DockStyle]::Fill
$tabs.Font = New-Object System.Drawing.Font("Segoe UI", 10)

$windowsTab = New-Object System.Windows.Forms.TabPage
$windowsTab.Text = "Windows Repairs"
$windowsFlow = New-TabFlowPanel
$windowsFlow.Controls.Add((New-SectionLabel -Text "Repair and recovery"))
$windowsFlow.Controls.Add((New-ActionButton -Text "DISM RestoreHealth" -OnClick { Invoke-UiAction -Name "DISM RestoreHealth" -Action { Repair-Windows } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "System File Checker (SFC)" -OnClick { Invoke-UiAction -Name "System File Checker" -Action { Repair-SystemFiles } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Check Disk (CHKDSK)" -OnClick { Invoke-UiAction -Name "Check Disk" -Action { Repair-Disk } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Windows Update Troubleshooter" -OnClick { Invoke-UiAction -Name "Windows Update Troubleshooter" -Action { Run-WindowsUpdateTroubleshooter } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "DISM Check and Repair" -OnClick { Invoke-UiAction -Name "DISM Check and Repair" -Action { Check-And-Repair-DISM } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Network Reset" -OnClick { Invoke-UiAction -Name "Network Reset" -Action { Reset-Network } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Windows Memory Diagnostic" -OnClick { Invoke-UiAction -Name "Windows Memory Diagnostic" -Action { Run-MemoryDiagnostic } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Windows Startup Repair" -OnClick { Invoke-UiAction -Name "Windows Startup Repair" -Action { Run-StartupRepair } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Windows Defender Full Scan" -OnClick { Invoke-UiAction -Name "Windows Defender Full Scan" -Action { Run-WindowsDefenderScan } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Reset Windows Update Components" -OnClick { Invoke-UiAction -Name "Reset Windows Update Components" -Action { Reset-WindowsUpdateComponents } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "List Installed Apps" -OnClick { Invoke-UiAction -Name "List Installed Apps" -Action { List-InstalledApps } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Network Diagnostics" -OnClick { Invoke-UiAction -Name "Network Diagnostics" -Action { Network-Diagnostics } }))
$windowsFlow.Controls.Add((New-ActionButton -Text "Factory Reset Device / Reinstall Windows" -OnClick { Invoke-UiAction -Name "Factory Reset" -Action { Factory-Reset } }))
$windowsTab.Controls.Add($windowsFlow)

$officeTab = New-Object System.Windows.Forms.TabPage
$officeTab.Text = "Office Repairs"
$officeFlow = New-TabFlowPanel
$officeFlow.Controls.Add((New-SectionLabel -Text "Microsoft Office"))
$officeFlow.Controls.Add((New-ActionButton -Text "Repair Microsoft Office" -OnClick { Invoke-UiAction -Name "Repair Microsoft Office" -Action { Repair-Office } }))
$officeFlow.Controls.Add((New-ActionButton -Text "Check for Microsoft Office Updates" -OnClick { Invoke-UiAction -Name "Check Office Updates" -Action { Check-OfficeUpdates } }))
$officeTab.Controls.Add($officeFlow)

$userTasksTab = New-Object System.Windows.Forms.TabPage
$userTasksTab.Text = "User Tasks"
$userFlow = New-TabFlowPanel
$userFlow.Controls.Add((New-SectionLabel -Text "Common tasks"))
$userFlow.Controls.Add((New-ActionButton -Text "Clean Temp Files" -OnClick { Invoke-UiAction -Name "Clean Temp Files" -Action { Clean-TempFiles } }))
$userFlow.Controls.Add((New-ActionButton -Text "Clear Teams Cache" -OnClick { Invoke-UiAction -Name "Clear Teams Cache" -Action { Clear-TeamsCache } }))
$userFlow.Controls.Add((New-SectionLabel -Text "Printer mapping"))
$userFlow.Controls.Add((New-ActionButton -Text "Map Sydney Printer" -OnClick { Invoke-UiAction -Name "Map Sydney Printer" -Action { Map-Printer -PrinterIP "192.168.23.10" } }))
$userFlow.Controls.Add((New-ActionButton -Text "Map Melbourne Printer" -OnClick { Invoke-UiAction -Name "Map Melbourne Printer" -Action { Map-Printer -PrinterIP "192.168.33.63" } }))
$userFlow.Controls.Add((New-ActionButton -Text "Map Melbourne Airport Printer" -OnClick { Invoke-UiAction -Name "Map Melbourne Airport Printer" -Action { Map-Printer -PrinterIP "192.168.43.250" } }))
$userFlow.Controls.Add((New-ActionButton -Text "Map Townsville Printer" -OnClick { Invoke-UiAction -Name "Map Townsville Printer" -Action { Map-Printer -PrinterIP "192.168.100.240" } }))
$userFlow.Controls.Add((New-ActionButton -Text "Map Brisbane Printer" -OnClick { Invoke-UiAction -Name "Map Brisbane Printer" -Action { Map-Printer -PrinterIP "192.168.20.242" } }))
$userFlow.Controls.Add((New-ActionButton -Text "Map Mackay Printer" -OnClick { Invoke-UiAction -Name "Map Mackay Printer" -Action { Map-Printer -PrinterIP "192.168.90.240" } }))
$userFlow.Controls.Add((New-ActionButton -Text "Install All Printers" -OnClick { Invoke-UiAction -Name "Install All Printers" -Action { Install-AllPrinters } }))
$userTasksTab.Controls.Add($userFlow)

$newPcTab = New-Object System.Windows.Forms.TabPage
$newPcTab.Text = "New PC Setup"
$newPcFlow = New-TabFlowPanel
$newPcFlow.Controls.Add((New-SectionLabel -Text "Provisioning and setup (green = completed; click to rerun)"))
$newPcFlow.Controls.Add((New-SetupButton -Id "wifi" -Text "Wi-Fi Manager - Scan and Connect" -Action { Show-WifiManager }))
$newPcFlow.Controls.Add((New-ActionButton -Text "Open New PC Files Folder" -OnClick { Open-NewPCFiles }))
$newPcFlow.Controls.Add((New-SetupButton -Id "ninite" -Text "Download and Open Ninite" -Action { Download-And-Open-Ninite } -Manual))
$newPcFlow.Controls.Add((New-SetupButton -Id "teams" -Text "Download MS Teams" -Action { Download-MS-Teams }))
$newPcFlow.Controls.Add((New-SetupButton -Id "rename" -Text "Change PC Name" -Action { Change-PCName }))
$newPcFlow.Controls.Add((New-SetupButton -Id "domain" -Text "Join RPI Domain" -Action { Join-Domain }))
$newPcFlow.Controls.Add((New-SetupButton -Id "entra" -Text "Join Microsoft Entra ID" -Action { Start-RepairEntraJoin }))
$newPcFlow.Controls.Add((New-SetupButton -Id "entra-verify" -Text "Verify Microsoft Entra Join" -Action { Test-RepairEntraJoin; if ((Get-RepairEntraState).EntraJoined) { Complete-SetupStep entra; Complete-SetupStep entra-verify } }))
$newPcFlow.Controls.Add((New-SetupButton -Id "windows-update" -Text "Update Windows" -Action { Update-Windows } -Manual))
$newPcFlow.Controls.Add((New-SetupButton -Id "adobe" -Text "Install Adobe Acrobat Reader 32-bit" -Action { Install-AdobeReader }))
$newPcFlow.Controls.Add((New-SetupButton -Id "hp" -Text "Remove HP Bloatware" -Action { Remove-HPBloatware } -Manual))
$newPcFlow.Controls.Add((New-SetupButton -Id "agent" -Text "Install First Focus Agent" -Action { Download-Agent }))
$newPcFlow.Controls.Add((New-SetupButton -Id "bluebeam" -Text "Install Bluebeam 21" -Action { Download-Bluebeam21 }))
$newPcFlow.Controls.Add((New-SetupButton -Id "revizto" -Text "Install Revizto" -Action { Download-Revizto }))
$newPcFlow.Controls.Add((New-SetupButton -Id "toshiba" -Text "Install Toshiba Universal Printer 2" -Action { Install-ToshibaUniversal2 }))
$newPcFlow.Controls.Add((New-SetupButton -Id "office" -Text "Microsoft 365 Office Installer (ODT)" -Action { Show-OfficeDeployment }))
$newPcFlow.Controls.Add((New-SetupButton -Id "outlook" -Text "Install Microsoft Outlook Classic" -Action { Download-And-Install-OutlookClassic } -Manual))
$newPcFlow.Controls.Add((New-ActionButton -Text "Refresh setup completion" -OnClick {
    try {
        if ((Get-RepairEntraState).EntraJoined) { Complete-SetupStep entra; Complete-SetupStep 'entra-verify' }
        $serial=(Get-CimInstance Win32_BIOS).SerialNumber
        if ($env:COMPUTERNAME -eq "RPI-$serial") { Complete-SetupStep rename 'Current hostname verified' }
        $cs=Get-CimInstance Win32_ComputerSystem
        if ($cs.PartOfDomain -and $cs.Domain -eq 'rootprojects.local') { Complete-SetupStep domain 'Domain membership verified' }
        if (Get-PrinterDriver -Name 'TOSHIBA Universal Printer 2' -ErrorAction SilentlyContinue) { Complete-SetupStep toshiba 'Driver verified' }
        Refresh-SetupButtons
    } catch { Show-ErrorDialog 'Setup progress' $_.Exception.Message }
}))
$newPcFlow.Controls.Add((New-ActionButton -Text "Reset setup checklist" -OnClick { if (Confirm-Action 'Clear recorded completion history? No software will be removed.') { $script:setupState=@{}; Save-SetupState; Refresh-SetupButtons } }))
$newPcTab.Controls.Add($newPcFlow)

$statusTab = New-Object System.Windows.Forms.TabPage
$statusTab.Text = "Device Status"
$statusPanel = New-Object System.Windows.Forms.TableLayoutPanel
$statusPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
$statusPanel.AutoScroll = $true
$statusPanel.Padding = New-Object System.Windows.Forms.Padding(20)
$statusPanel.BackColor = [System.Drawing.Color]::WhiteSmoke
$statusPanel.ColumnCount = 2
$statusPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 150)))
$statusPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$statusPanel.RowCount = 0

foreach ($statusName in @("BitLocker", "Activation", "Domain", "Entra", "Intune", "Windows Update")) {
    $row = $statusPanel.RowCount
    $statusPanel.RowCount++
    $statusPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 46)))
    $nameLabel = New-Object System.Windows.Forms.Label
    $nameLabel.Text = $statusName
    $nameLabel.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10)
    $nameLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $nameLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $valueLabel = New-Object System.Windows.Forms.Label
    $valueLabel.Text = "Not checked"
    $valueLabel.Font = New-Object System.Drawing.Font("Segoe UI", 10)
    $valueLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $valueLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $statusPanel.Controls.Add($nameLabel, 0, $row)
    $statusPanel.Controls.Add($valueLabel, 1, $row)
    $script:statusValueLabels[$statusName] = $valueLabel
}
$statusPanel.RowCount++
$statusPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 55)))
$refreshStatusButton = New-ActionButton -Text "Refresh Device Status" -OnClick { Invoke-UiAction -Name "Refresh Device Status" -Action { Update-DeviceStatus } }
$refreshStatusButton.Width = 250
$statusPanel.Controls.Add($refreshStatusButton, 0, $statusPanel.RowCount - 1)
$statusPanel.SetColumnSpan($refreshStatusButton, 2)
$statusTab.Controls.Add($statusPanel)

$adminTab = New-Object System.Windows.Forms.TabPage
$adminTab.Text = "Admin Scripts"
$adminFlow = New-TabFlowPanel
$adminFlow.Controls.Add((New-SectionLabel -Text "Exchange Online"))
$adminInfo = New-Object System.Windows.Forms.Label
$adminInfo.Text = "Microsoft 365 sign-in is requested only when one of these Exchange actions is run. An existing connection is reused."
$adminInfo.AutoSize = $true
$adminInfo.MaximumSize = New-Object System.Drawing.Size(620, 0)
$adminInfo.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
$adminInfo.ForeColor = [System.Drawing.Color]::DimGray
$adminFlow.Controls.Add($adminInfo)
$adminFlow.Controls.Add((New-ActionButton -Text "Set User Calendar Permission" -OnClick { Invoke-UiAction -Name "Set User Calendar Permission" -Action { Set-ExchangeCalendarAccess } }))
$adminFlow.Controls.Add((New-ActionButton -Text "Configure Mail Forwarding" -OnClick { Invoke-UiAction -Name "Configure Mail Forwarding" -Action { Set-ExchangeMailForwarding } }))
$adminFlow.Controls.Add((New-ActionButton -Text "Remove Mail Forwarding" -OnClick { Invoke-UiAction -Name "Remove Mail Forwarding" -Action { Clear-ExchangeMailForwarding } }))
$adminFlow.Controls.Add((New-ActionButton -Text "Enable Out of Office" -OnClick { Invoke-UiAction -Name "Enable Out of Office" -Action { Set-ExchangeOutOfOffice } }))
$adminFlow.Controls.Add((New-ActionButton -Text "Disable Out of Office" -OnClick { Invoke-UiAction -Name "Disable Out of Office" -Action { Disable-ExchangeOutOfOffice } }))
$adminTab.Controls.Add($adminFlow)

$tabs.TabPages.Add($windowsTab)
$tabs.TabPages.Add($officeTab)
$tabs.TabPages.Add($userTasksTab)
$tabs.TabPages.Add($newPcTab)
$tabs.TabPages.Add($statusTab)
$tabs.TabPages.Add($adminTab)

$searchBox.Add_TextChanged({
    $query = $searchBox.Text.Trim()
    $firstMatchingTab = $null
    foreach ($button in $script:actionButtons) {
        $button.Visible = [string]::IsNullOrWhiteSpace($query) -or $button.Text.IndexOf($query, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
        if ($button.Visible -and -not [string]::IsNullOrWhiteSpace($query) -and -not $firstMatchingTab) {
            $parent = $button.Parent
            while ($parent -and $parent -isnot [System.Windows.Forms.TabPage]) { $parent = $parent.Parent }
            if ($parent -is [System.Windows.Forms.TabPage]) { $firstMatchingTab = $parent }
        }
    }
    if ($firstMatchingTab) { $tabs.SelectedTab = $firstMatchingTab }
})

$splitContainer.Panel1.Controls.Add($tabs)

$logPanel = New-Object System.Windows.Forms.Panel
$logPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
$logPanel.BackColor = [System.Drawing.Color]::FromArgb(20, 22, 28)

$logToolbar = New-Object System.Windows.Forms.FlowLayoutPanel
$logToolbar.Dock = [System.Windows.Forms.DockStyle]::Top
$logToolbar.Height = 48
$logToolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
$logToolbar.WrapContents = $false
$logToolbar.Padding = New-Object System.Windows.Forms.Padding(10, 9, 10, 8)
$logToolbar.BackColor = [System.Drawing.Color]::FromArgb(30, 34, 42)

$clearLogButton = New-Object System.Windows.Forms.Button
$clearLogButton.Text = "Clear Log"
$clearLogButton.Width = 100
$clearLogButton.Height = 28
$clearLogButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$clearLogButton.BackColor = [System.Drawing.Color]::FromArgb(84, 101, 255)
$clearLogButton.ForeColor = [System.Drawing.Color]::White
$clearLogButton.Add_Click({
    $script:logBox.Clear()
    Write-Log -Message "Log cleared." -Level "Info"
})

$openAppsButton = New-Object System.Windows.Forms.Button
$openAppsButton.Text = "Open C:\apps"
$openAppsButton.Width = 120
$openAppsButton.Height = 28
$openAppsButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$openAppsButton.BackColor = [System.Drawing.Color]::FromArgb(56, 117, 215)
$openAppsButton.ForeColor = [System.Drawing.Color]::White
$openAppsButton.Add_Click({
    Invoke-UiAction -Name "Open Apps Folder" -Action {
        Ensure-Directory -Path $script:appsPath
        Start-LoggedProcess -FilePath "explorer.exe" -Arguments $script:appsPath -Description "C:\apps"
    }
})

$logToolbar.Controls.Add($clearLogButton)
$logToolbar.Controls.Add($openAppsButton)

$script:logBox = New-Object System.Windows.Forms.RichTextBox
$script:logBox.Dock = [System.Windows.Forms.DockStyle]::Fill
$script:logBox.ReadOnly = $true
$script:logBox.BackColor = [System.Drawing.Color]::FromArgb(17, 19, 24)
$script:logBox.ForeColor = [System.Drawing.Color]::Gainsboro
$script:logBox.Font = New-Object System.Drawing.Font("Consolas", 10)
$script:logBox.BorderStyle = [System.Windows.Forms.BorderStyle]::None

$logPanel.Controls.Add($script:logBox)
$logPanel.Controls.Add($logToolbar)
$splitContainer.Panel2.Controls.Add($logPanel)

$statusStrip = New-Object System.Windows.Forms.StatusStrip
$statusStrip.BackColor = [System.Drawing.Color]::FromArgb(238, 240, 244)
$script:statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$script:statusLabel.Spring = $true
$script:statusLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$script:statusLabel.Text = "Ready"
$statusStrip.Items.Add($script:statusLabel) | Out-Null

$script:mainForm.Controls.Add($splitContainer)
$script:mainForm.Controls.Add($searchPanel)
$script:mainForm.Controls.Add($headerPanel)
$script:mainForm.Controls.Add($statusStrip)

$script:mainForm.Add_Shown({
    try {
        Set-Status -Message "Initializing support folders"
        Initialize-SupportFiles
        Initialize-SetupState
        Update-SetupDetectedState
        Set-Status -Message "Ready"
        Write-Log -Message "Device status checks are available from the Device Status tab." -Level "Info"
    } catch {
        Write-Log -Message "Initialization failed. $($_.Exception.Message)" -Level "Error"
        Set-Status -Message "Initialization failed"
    }
})

if ($SmokeTest) {
    try {
        Initialize-SupportFiles
        Initialize-SetupState
        Set-Status -Message "Smoke test complete"
    } catch {
        Write-Log -Message "Smoke test failed. $($_.Exception.Message)" -Level "Error"
        throw
    } finally {
        $script:mainForm.Close()
        $script:mainForm.Dispose()
        [System.Windows.Forms.Application]::Exit()
    }
} else {
    [void]$script:mainForm.ShowDialog()
}
