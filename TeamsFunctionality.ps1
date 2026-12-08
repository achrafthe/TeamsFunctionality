#requires -Version 7.0
# =====================================================================
# DFDS - TEAMS VOICE PROVISIONING
# PowerShell 7 | MicrosoftTeams module
#
# Reference user -> editable policies -> target user
# Phone number scanner (00-99 + custom base)
# Call Queue membership (standalone or included in Apply All)
#
# Run in the same PowerShell 7 session to reuse an existing Teams
# connection. Run with an account that has the required Teams roles.
# =====================================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------------
# GLOBAL STATE
# ---------------------------------------------------------------------
$script:Connected = $false
$script:TenantName = ""
$script:ReferenceUser = $null
$script:TargetUser = $null
$script:ScanResults = [System.Collections.Generic.List[object]]::new()
$script:PhoneOwnerCache = @{}
$script:QueueData = @()
$script:SelectedQueueIds = [System.Collections.Generic.HashSet[string]]::new()
$script:ScanCancelled = $false
$script:QueueUpdating = $false
$script:PolicyControls = @{}

$script:ThemePalettes = @{
    "Midnight" = @{
        Form = [System.Drawing.Color]::FromArgb(24,27,33); Panel = [System.Drawing.Color]::FromArgb(31,35,43)
        Surface = [System.Drawing.Color]::FromArgb(39,44,54); Input = [System.Drawing.Color]::FromArgb(23,26,32)
        Text = [System.Drawing.Color]::FromArgb(235,238,243); Muted = [System.Drawing.Color]::FromArgb(154,164,178)
        Accent = [System.Drawing.Color]::FromArgb(45,130,230); Accent2 = [System.Drawing.Color]::FromArgb(37,169,130)
        Warning = [System.Drawing.Color]::FromArgb(221,145,55); Danger = [System.Drawing.Color]::FromArgb(190,65,72)
        Border = [System.Drawing.Color]::FromArgb(58,65,77)
    }
    "DFDS Blue" = @{
        Form = [System.Drawing.Color]::FromArgb(239,245,251); Panel = [System.Drawing.Color]::FromArgb(218,232,246)
        Surface = [System.Drawing.Color]::FromArgb(196,218,239); Input = [System.Drawing.Color]::White
        Text = [System.Drawing.Color]::FromArgb(22,48,76); Muted = [System.Drawing.Color]::FromArgb(83,111,139)
        Accent = [System.Drawing.Color]::FromArgb(0,91,170); Accent2 = [System.Drawing.Color]::FromArgb(0,132,112)
        Warning = [System.Drawing.Color]::FromArgb(190,119,25); Danger = [System.Drawing.Color]::FromArgb(174,52,62)
        Border = [System.Drawing.Color]::FromArgb(166,190,214)
    }
    "Emerald" = @{
        Form = [System.Drawing.Color]::FromArgb(22,35,34); Panel = [System.Drawing.Color]::FromArgb(29,49,46)
        Surface = [System.Drawing.Color]::FromArgb(39,64,59); Input = [System.Drawing.Color]::FromArgb(17,29,28)
        Text = [System.Drawing.Color]::FromArgb(231,245,239); Muted = [System.Drawing.Color]::FromArgb(151,181,169)
        Accent = [System.Drawing.Color]::FromArgb(37,164,125); Accent2 = [System.Drawing.Color]::FromArgb(75,190,145)
        Warning = [System.Drawing.Color]::FromArgb(218,160,67); Danger = [System.Drawing.Color]::FromArgb(190,75,80)
        Border = [System.Drawing.Color]::FromArgb(58,88,79)
    }
    "Gotham Noir" = @{
        Form = [System.Drawing.Color]::FromArgb(19,24,34); Panel = [System.Drawing.Color]::FromArgb(27,35,49)
        Surface = [System.Drawing.Color]::FromArgb(39,49,66); Input = [System.Drawing.Color]::FromArgb(14,19,28)
        Text = [System.Drawing.Color]::FromArgb(232,239,249); Muted = [System.Drawing.Color]::FromArgb(151,169,194)
        Accent = [System.Drawing.Color]::FromArgb(245,190,66); Accent2 = [System.Drawing.Color]::FromArgb(63,151,220)
        Warning = [System.Drawing.Color]::FromArgb(245,190,66); Danger = [System.Drawing.Color]::FromArgb(194,66,78)
        Border = [System.Drawing.Color]::FromArgb(61,76,99)
    }
    "Wakanda Violet" = @{
        Form = [System.Drawing.Color]::FromArgb(24,19,38); Panel = [System.Drawing.Color]::FromArgb(38,28,57)
        Surface = [System.Drawing.Color]::FromArgb(55,39,79); Input = [System.Drawing.Color]::FromArgb(18,14,30)
        Text = [System.Drawing.Color]::FromArgb(244,235,255); Muted = [System.Drawing.Color]::FromArgb(181,160,207)
        Accent = [System.Drawing.Color]::FromArgb(171,111,235); Accent2 = [System.Drawing.Color]::FromArgb(48,190,180)
        Warning = [System.Drawing.Color]::FromArgb(231,176,74); Danger = [System.Drawing.Color]::FromArgb(203,76,106)
        Border = [System.Drawing.Color]::FromArgb(82,62,111)
    }
    "Matrix Terminal" = @{
        Form = [System.Drawing.Color]::FromArgb(8,18,13); Panel = [System.Drawing.Color]::FromArgb(12,30,20)
        Surface = [System.Drawing.Color]::FromArgb(17,45,29); Input = [System.Drawing.Color]::FromArgb(4,12,8)
        Text = [System.Drawing.Color]::FromArgb(205,255,218); Muted = [System.Drawing.Color]::FromArgb(111,183,133)
        Accent = [System.Drawing.Color]::FromArgb(55,220,105); Accent2 = [System.Drawing.Color]::FromArgb(30,170,115)
        Warning = [System.Drawing.Color]::FromArgb(210,190,70); Danger = [System.Drawing.Color]::FromArgb(190,70,75)
        Border = [System.Drawing.Color]::FromArgb(35,92,55)
    }
    "Arrakis Spice" = @{
        Form = [System.Drawing.Color]::FromArgb(39,29,22); Panel = [System.Drawing.Color]::FromArgb(55,41,29)
        Surface = [System.Drawing.Color]::FromArgb(75,54,36); Input = [System.Drawing.Color]::FromArgb(28,21,16)
        Text = [System.Drawing.Color]::FromArgb(250,237,214); Muted = [System.Drawing.Color]::FromArgb(197,166,127)
        Accent = [System.Drawing.Color]::FromArgb(219,139,55); Accent2 = [System.Drawing.Color]::FromArgb(81,157,160)
        Warning = [System.Drawing.Color]::FromArgb(240,184,74); Danger = [System.Drawing.Color]::FromArgb(187,75,53)
        Border = [System.Drawing.Color]::FromArgb(112,79,48)
    }
    "Tokyo Neon" = @{
        Form = [System.Drawing.Color]::FromArgb(20,17,35); Panel = [System.Drawing.Color]::FromArgb(34,25,54)
        Surface = [System.Drawing.Color]::FromArgb(49,34,75); Input = [System.Drawing.Color]::FromArgb(14,12,27)
        Text = [System.Drawing.Color]::FromArgb(248,239,255); Muted = [System.Drawing.Color]::FromArgb(185,160,207)
        Accent = [System.Drawing.Color]::FromArgb(255,74,166); Accent2 = [System.Drawing.Color]::FromArgb(47,220,220)
        Warning = [System.Drawing.Color]::FromArgb(255,190,75); Danger = [System.Drawing.Color]::FromArgb(230,65,95)
        Border = [System.Drawing.Color]::FromArgb(89,58,116)
    }
    "Retro Arcade" = @{
        Form = [System.Drawing.Color]::FromArgb(25,22,48); Panel = [System.Drawing.Color]::FromArgb(37,31,70)
        Surface = [System.Drawing.Color]::FromArgb(55,44,95); Input = [System.Drawing.Color]::FromArgb(16,14,36)
        Text = [System.Drawing.Color]::FromArgb(245,241,255); Muted = [System.Drawing.Color]::FromArgb(174,164,211)
        Accent = [System.Drawing.Color]::FromArgb(255,92,92); Accent2 = [System.Drawing.Color]::FromArgb(75,220,170)
        Warning = [System.Drawing.Color]::FromArgb(255,205,75); Danger = [System.Drawing.Color]::FromArgb(222,70,100)
        Border = [System.Drawing.Color]::FromArgb(78,67,128)
    }
    "Arctic Glass" = @{
        Form = [System.Drawing.Color]::FromArgb(229,240,247); Panel = [System.Drawing.Color]::FromArgb(208,228,239)
        Surface = [System.Drawing.Color]::FromArgb(190,216,231); Input = [System.Drawing.Color]::FromArgb(248,252,255)
        Text = [System.Drawing.Color]::FromArgb(24,48,65); Muted = [System.Drawing.Color]::FromArgb(83,115,134)
        Accent = [System.Drawing.Color]::FromArgb(0,126,167); Accent2 = [System.Drawing.Color]::FromArgb(0,145,126)
        Warning = [System.Drawing.Color]::FromArgb(181,119,32); Danger = [System.Drawing.Color]::FromArgb(177,62,75)
        Border = [System.Drawing.Color]::FromArgb(151,190,210)
    }
    "Crimson Ops" = @{
        Form = [System.Drawing.Color]::FromArgb(29,20,25); Panel = [System.Drawing.Color]::FromArgb(45,28,36)
        Surface = [System.Drawing.Color]::FromArgb(65,37,47); Input = [System.Drawing.Color]::FromArgb(19,13,17)
        Text = [System.Drawing.Color]::FromArgb(250,235,238); Muted = [System.Drawing.Color]::FromArgb(190,151,160)
        Accent = [System.Drawing.Color]::FromArgb(220,65,91); Accent2 = [System.Drawing.Color]::FromArgb(204,139,74)
        Warning = [System.Drawing.Color]::FromArgb(232,170,76); Danger = [System.Drawing.Color]::FromArgb(240,75,85)
        Border = [System.Drawing.Color]::FromArgb(96,57,69)
    }
    "Ocean Depths" = @{
        Form = [System.Drawing.Color]::FromArgb(12,28,42); Panel = [System.Drawing.Color]::FromArgb(18,43,61)
        Surface = [System.Drawing.Color]::FromArgb(27,61,82); Input = [System.Drawing.Color]::FromArgb(7,20,32)
        Text = [System.Drawing.Color]::FromArgb(225,243,250); Muted = [System.Drawing.Color]::FromArgb(137,177,194)
        Accent = [System.Drawing.Color]::FromArgb(46,170,210); Accent2 = [System.Drawing.Color]::FromArgb(48,190,158)
        Warning = [System.Drawing.Color]::FromArgb(231,174,83); Danger = [System.Drawing.Color]::FromArgb(204,81,91)
        Border = [System.Drawing.Color]::FromArgb(43,89,111)
    }
}

$script:ActiveTheme = 'Midnight'


$script:PolicyDefinitions = @(
    @{ Label="Online Voice Routing Policy"; Key="OnlineVoiceRoutingPolicy"; Property="OnlineVoiceRoutingPolicy"; Grant="Grant-CsOnlineVoiceRoutingPolicy"; List="Get-CsOnlineVoiceRoutingPolicy" },
    @{ Label="Tenant Dial Plan"; Key="TenantDialPlan"; Property="TenantDialPlan"; Grant="Grant-CsTenantDialPlan"; List="Get-CsTenantDialPlan" },
    @{ Label="Teams Calling Policy"; Key="TeamsCallingPolicy"; Property="TeamsCallingPolicy"; Grant="Grant-CsTeamsCallingPolicy"; List="Get-CsTeamsCallingPolicy" },
    @{ Label="Emergency Calling Policy"; Key="TeamsEmergencyCallingPolicy"; Property="TeamsEmergencyCallingPolicy"; Grant="Grant-CsTeamsEmergencyCallingPolicy"; List="Get-CsTeamsEmergencyCallingPolicy" },
    @{ Label="Emergency Call Routing Policy"; Key="TeamsEmergencyCallRoutingPolicy"; Property="TeamsEmergencyCallRoutingPolicy"; Grant="Grant-CsTeamsEmergencyCallRoutingPolicy"; List="Get-CsTeamsEmergencyCallRoutingPolicy" }
)

# ---------------------------------------------------------------------
# GENERAL HELPERS
# ---------------------------------------------------------------------
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    if ($script:LogBox -and -not $script:LogBox.IsDisposed) {
        $script:LogBox.AppendText("[$(Get-Date -Format 'HH:mm:ss')] [$Level] $Message`r`n")
        $script:LogBox.SelectionStart = $script:LogBox.TextLength
        $script:LogBox.ScrollToCaret()
    }
}
function Set-Status {
    param([string]$Message)
    if ($script:StatusLabel) { $script:StatusLabel.Text = $Message }
}
function Show-Message {
    param([string]$Message, [string]$Title="DFDS Teams Voice", [string]$Type="Information")
    $icon = [Windows.Forms.MessageBoxIcon]::$Type
    [void][Windows.Forms.MessageBox]::Show($Message,$Title,[Windows.Forms.MessageBoxButtons]::OK,$icon)
}
function Confirm-Action {
    param([string]$Message,[string]$Title="Confirm Changes")
    return ([Windows.Forms.MessageBox]::Show($Message,$Title,[Windows.Forms.MessageBoxButtons]::YesNo,[Windows.Forms.MessageBoxIcon]::Question) -eq [Windows.Forms.DialogResult]::Yes)
}
function Test-TeamsModule {
    try {
        if (-not (Get-Module -ListAvailable -Name MicrosoftTeams)) { return $false }
        Import-Module MicrosoftTeams -ErrorAction Stop -WarningAction SilentlyContinue
        return $true
    } catch { return $false }
}
function Test-ExistingTeamsConnection {
    try {
        if (-not (Get-Command Get-CsTenant -ErrorAction SilentlyContinue) -and -not (Test-TeamsModule)) { return $false }
        $tenant = Get-CsTenant -ErrorAction Stop
        if ($tenant) {
            $script:Connected = $true
            $script:TenantName = [string]$tenant.DisplayName
            return $true
        }
        return $false
    } catch { $script:Connected=$false; return $false }
}
function Update-ConnectionUI {
    param([bool]$Connected)
    $script:Connected = $Connected
    if ($Connected) {
        $script:ConnectionStatus.Text = "● Connected"
        $script:ConnectionStatus.ForeColor = $script:C.Green
        $script:ConnectionInfo.Text = "Tenant: $script:TenantName"
    } else {
        $script:ConnectionStatus.Text = "● Not connected"
        $script:ConnectionStatus.ForeColor = $script:C.Red
        $script:ConnectionInfo.Text = "Connect to Microsoft Teams to continue."
    }
    foreach ($control in @($script:FetchReferenceButton,$script:FetchTargetButton,$script:RefreshTargetConfigButton,$script:FetchScannerReferenceButton,$script:LoadQueuesButton)) {
        if ($control) { $control.Enabled = $Connected }
    }
}
function Require-TeamsConnection {
    if (Test-ExistingTeamsConnection) {
        Update-ConnectionUI $true
        return $true
    }
    Update-ConnectionUI $false
    Show-Message "No active Microsoft Teams connection was detected. Connect first." "Not Connected" "Warning"
    return $false
}
function Get-UserInfo {
    param([string]$Identity)
    try { return Get-CsOnlineUser -Identity $Identity -ErrorAction Stop }
    catch { Write-Log "Could not retrieve user '$Identity': $_" "ERROR"; return $null }
}
function Normalize-PhoneNumber {
    param([string]$Number)
    if ([string]::IsNullOrWhiteSpace($Number)) { return "" }
    return ($Number.Trim() -replace '^(?i)tel:','').Trim()
}
function Get-NumberBase {
    param([string]$PhoneNumber)
    $number = Normalize-PhoneNumber $PhoneNumber
    if ($number.Length -lt 3) { return $null }
    return $number.Substring(0,$number.Length-2)
}
function Get-TargetIdentity {
    $identity = $script:TargetUserBox.Text.Trim()
    if (-not $identity) { return $null }
    if (-not $script:TargetUser -or $script:TargetUser.UserPrincipalName -ne $identity) {
        $script:TargetUser = Get-UserInfo $identity
    }
    if (-not $script:TargetUser) { return $null }
    return [string]$script:TargetUser.UserPrincipalName
}


function Set-TeamsTheme {
    param([string]$Name)
    if (-not $script:ThemePalettes.ContainsKey($Name)) { return }
    $p = $script:ThemePalettes[$Name]
    $script:C = @{
        Navy=$p.Accent; Blue=$p.Accent; Green=$p.Accent2; Red=$p.Danger
        Orange=$p.Warning; Background=$p.Form; White=$p.Surface
        Text=$p.Text; Muted=$p.Muted; Panel=$p.Panel; Surface=$p.Surface
        Input=$p.Input; Border=$p.Border; Accent=$p.Accent; Accent2=$p.Accent2
    }
    $form.SuspendLayout()
    $form.BackColor=$p.Form; $form.ForeColor=$p.Text
    $queue = New-Object 'System.Collections.Generic.Queue[System.Windows.Forms.Control]'
    foreach($control in $form.Controls){$queue.Enqueue($control)}
    while($queue.Count -gt 0){
        $control=$queue.Dequeue()
        foreach($child in $control.Controls){$queue.Enqueue($child)}
        if($control -is [Windows.Forms.TabPage] -or $control -is [Windows.Forms.Panel] -or $control -is [Windows.Forms.GroupBox]){
            $control.BackColor=if($control -eq $header){$p.Panel}else{$p.Form}
            if($control -is [Windows.Forms.GroupBox]){$control.ForeColor=$p.Accent}
        }
        elseif($control -is [Windows.Forms.TextBox] -or $control -is [Windows.Forms.ComboBox] -or $control -is [Windows.Forms.ListBox] -or $control -is [Windows.Forms.CheckedListBox]){
            $control.BackColor=$p.Input; $control.ForeColor=$p.Text
        }
        elseif($control -is [Windows.Forms.DataGridView]){
            $control.BackgroundColor=$p.Input; $control.GridColor=$p.Border
            $control.EnableHeadersVisualStyles=$false
            $control.ColumnHeadersDefaultCellStyle.BackColor=$p.Surface
            $control.ColumnHeadersDefaultCellStyle.ForeColor=$p.Text
            $control.DefaultCellStyle.BackColor=$p.Input
            $control.DefaultCellStyle.ForeColor=$p.Text
            $control.DefaultCellStyle.SelectionBackColor=$p.Accent
            $control.DefaultCellStyle.SelectionForeColor=[Drawing.Color]::White
            $control.AlternatingRowsDefaultCellStyle.BackColor=$p.Surface
        }
        elseif($control -is [Windows.Forms.Button]){
            $control.ForeColor=[Drawing.Color]::White
            if($control.Text -match 'Cancel|Clear'){$control.BackColor=$p.Danger}
            elseif($control.Text -match 'Assign|Apply|Scan 00|Select All|Add Target'){$control.BackColor=$p.Accent2}
            elseif($control.Text -match 'Export|Connect|Fetch|Load|Refresh|Recheck|Custom|Open|Copy'){$control.BackColor=$p.Accent}
            else{$control.BackColor=$p.Surface;$control.ForeColor=$p.Text}
        }
        elseif($control -is [Windows.Forms.CheckBox] -or $control -is [Windows.Forms.RadioButton]){
            $control.ForeColor=$p.Text; $control.BackColor=[Drawing.Color]::Transparent
        }
        elseif($control -is [Windows.Forms.Label]){
            $control.ForeColor=$p.Text
            if($control.Text -match 'No .*loaded|not loaded|Checking|Ready|Range is derived'){$control.ForeColor=$p.Muted}
        }
        elseif($control -is [Windows.Forms.TabControl]){
            $control.BackColor=$p.Form; $control.ForeColor=$p.Text
        }
    }
    $header.BackColor=$p.Panel
    $ht.ForeColor=$p.Text
    $hs.ForeColor=$p.Muted
    $cp.BackColor=$p.Panel
    $statusPanel.BackColor=$p.Surface
    $statusStrip.BackColor=$p.Surface
    $statusStrip.ForeColor=$p.Text
    $script:StatusLabel.ForeColor=$p.Text
    $themePicker.BackColor=$p.Input
    $themePicker.ForeColor=$p.Text
    $form.ResumeLayout($true)
    $form.Refresh()
}

# ---------------------------------------------------------------------
# GUI CONTROL HELPERS
# ---------------------------------------------------------------------
function New-Label {
    param([string]$Text,[int]$X,[int]$Y,[int]$Width=150,[int]$Height=24,[bool]$Bold=$false)
    $c=New-Object Windows.Forms.Label
    $c.Text=$Text; $c.Location=[Drawing.Point]::new($X,$Y); $c.Size=[Drawing.Size]::new($Width,$Height)
    $c.ForeColor=$script:C.Text
    $c.Font=if($Bold){[Drawing.Font]::new("Segoe UI",9,[Drawing.FontStyle]::Bold)}else{[Drawing.Font]::new("Segoe UI",9)}
    return $c
}
function New-TextBox {
    param([int]$X,[int]$Y,[int]$Width,[string]$Text="",[bool]$ReadOnly=$false)
    $c=New-Object Windows.Forms.TextBox
    $c.Location=[Drawing.Point]::new($X,$Y); $c.Size=[Drawing.Size]::new($Width,27)
    $c.Text=$Text; $c.ReadOnly=$ReadOnly; $c.Font=[Drawing.Font]::new("Segoe UI",9)
    $c.BorderStyle=[Windows.Forms.BorderStyle]::FixedSingle
    $c.BackColor=if($ReadOnly){[Drawing.Color]::FromArgb(240,243,246)}else{[Drawing.Color]::White}
    return $c
}
function New-Button {
    param([string]$Text,[int]$X,[int]$Y,[int]$Width,[int]$Height=32,[Drawing.Color]$Color=[Drawing.Color]::Empty)
    $b=New-Object Windows.Forms.Button
    $b.Text=$Text; $b.Location=[Drawing.Point]::new($X,$Y); $b.Size=[Drawing.Size]::new($Width,$Height)
    $b.FlatStyle=[Windows.Forms.FlatStyle]::Flat; $b.FlatAppearance.BorderSize=0
    $b.BackColor=if($Color -eq [Drawing.Color]::Empty){$script:C.Blue}else{$Color}
    $b.ForeColor=[Drawing.Color]::White; $b.Font=[Drawing.Font]::new("Segoe UI",9,[Drawing.FontStyle]::Bold)
    $b.Cursor=[Windows.Forms.Cursors]::Hand
    return $b
}
function New-Combo {
    param([int]$X,[int]$Y,[int]$Width)
    $c=New-Object Windows.Forms.ComboBox
    $c.Location=[Drawing.Point]::new($X,$Y); $c.Size=[Drawing.Size]::new($Width,27)
    $c.DropDownStyle=[Windows.Forms.ComboBoxStyle]::DropDown; $c.Font=[Drawing.Font]::new("Segoe UI",9)
    return $c
}
function New-Group {
    param([string]$Text,[int]$X,[int]$Y,[int]$Width,[int]$Height)
    $g=New-Object Windows.Forms.GroupBox
    $g.Text=$Text; $g.Location=[Drawing.Point]::new($X,$Y); $g.Size=[Drawing.Size]::new($Width,$Height)
    $g.ForeColor=$script:C.Navy; $g.Font=[Drawing.Font]::new("Segoe UI",9,[Drawing.FontStyle]::Bold)
    return $g
}

# ---------------------------------------------------------------------
# POLICIES
# ---------------------------------------------------------------------
function Load-PolicyLists {
    foreach($d in $script:PolicyDefinitions) {
        $combo=$script:PolicyControls[$d.Key]
        $combo.Items.Clear()
        try {
            if(Get-Command -Name $d.List -ErrorAction SilentlyContinue) {
                foreach($item in (& $d.List -ErrorAction Stop)) {
                    $name=if($item.Identity){[string]$item.Identity}elseif($item.Name){[string]$item.Name}else{""}
                    if($name -and -not $combo.Items.Contains($name)){[void]$combo.Items.Add($name)}
                }
            }
        } catch { Write-Log "Could not load $($d.Label): $_" "WARN" }
    }
    Write-Log "Policy dropdowns loaded."
}
function Get-UserPolicyValue {
    param([object]$User,[string]$PolicyType,[string]$Property)
    $value=$User.$Property
    if(-not [string]::IsNullOrWhiteSpace([string]$value)){return [string]$value}
    try {
        $assignments=Get-CsUserPolicyAssignment -Identity $User.UserPrincipalName -PolicyType $PolicyType -ErrorAction Stop
        $assignment=$assignments | Where-Object {$_.PolicyType -eq $PolicyType} | Select-Object -First 1
        if($assignment -and $assignment.PolicyName){return [string]$assignment.PolicyName}
    } catch { Write-Log "Could not read $PolicyType for $($User.UserPrincipalName): $_" "WARN" }
    return ""
}
function Load-ReferencePolicies {
    param([object]$User)
    foreach($d in $script:PolicyDefinitions) {
        $script:PolicyControls[$d.Key].Text=Get-UserPolicyValue -User $User -PolicyType $d.Key -Property $d.Property
    }
    $script:EnterpriseVoiceCheck.Checked=[bool]$User.EnterpriseVoiceEnabled
    $number=Normalize-PhoneNumber $User.LineURI
    if($number) {
        $base=Get-NumberBase $number
        $script:PhoneNumberBox.Text=$number
        $script:ReferencePhoneLabel.Text="Reference number: $number"
        if($base){$script:ScanBaseBox.Text=$base;$script:ScanStartBox.Text="00";$script:ScanEndBox.Text="99"}
        $script:ScannerReferencePhone.Text="Reference number: $number"
    } else {
        $script:PhoneNumberBox.Clear()
        $script:ReferencePhoneLabel.Text="Reference user has no phone number."
        $script:ScannerReferencePhone.Text="No phone number found."
    }
}
function Apply-UserPolicies {
    param([string]$Identity)
    $success=0; $failed=0
    foreach($d in $script:PolicyDefinitions) {
        $policyName=$script:PolicyControls[$d.Key].Text.Trim()
        if([string]::IsNullOrWhiteSpace($policyName)){
            $policyName="Global"
            Write-Log "$($d.Label) is empty; applying Global policy."
        }
        try {
            if(-not (Get-Command -Name $d.Grant -ErrorAction SilentlyContinue)){throw "Cmdlet $($d.Grant) is not available."}
            if($policyName -eq "Global"){& $d.Grant -Identity $Identity -PolicyName $null -ErrorAction Stop}
            else {& $d.Grant -Identity $Identity -PolicyName $policyName -ErrorAction Stop}
            Write-Log "Applied $($d.Label): $policyName"; $success++
        } catch { Write-Log "Failed to apply $($d.Label): $_" "ERROR"; $failed++ }
    }
    return [pscustomobject]@{Success=$success;Failed=$failed}
}

# ---------------------------------------------------------------------
# TARGET CONFIGURATION DISPLAY
# ---------------------------------------------------------------------
function Show-TargetConfiguration {
    param([object]$User)
    if(-not $User){return}
    $lines=[System.Collections.Generic.List[string]]::new()
    $lines.Add("User: $($User.DisplayName)  |  $($User.UserPrincipalName)")
    $lines.Add("Enterprise Voice: $($User.EnterpriseVoiceEnabled)  |  Phone: $(Normalize-PhoneNumber $User.LineURI)")
    foreach($d in $script:PolicyDefinitions) {
        $value=Get-UserPolicyValue -User $User -PolicyType $d.Key -Property $d.Property
        if(-not $value){$value="Global / Not directly assigned"}
        $lines.Add("$($d.Label): $value")
    }
    $number=Normalize-PhoneNumber $User.LineURI
    if($number) {
        try {
            $a=Get-CsPhoneNumberAssignment -TelephoneNumber $number -ErrorAction Stop
            if($a) {
                $lines.Add("Number type: $($a.NumberType)  |  Assignment status: $($a.PstnAssignmentStatus)")
            } else {$lines.Add("Number details: no assignment record returned")}
        } catch {$lines.Add("Number details: unable to retrieve ($($_.Exception.Message))")}
    }
    $script:TargetConfigBox.Text=$lines -join "`r`n"
    Write-Log "Target configuration displayed for $($User.UserPrincipalName)."
}
function Refresh-TargetConfiguration {
    if(-not (Require-TeamsConnection)){return}
    $identity=$script:TargetUserBox.Text.Trim()
    if(-not $identity){Show-Message "Enter the target user first." "Target Required" "Warning";return}
    Set-Status "Refreshing target configuration..."
    $user=Get-UserInfo $identity
    if(-not $user){Show-Message "Could not retrieve the target user." "User Not Found" "Error";return}
    $script:TargetUser=$user
    $script:QueueTargetBox.Text=$user.UserPrincipalName
    $script:TargetInfoLabel.Text="$($user.DisplayName)  |  $($user.UserPrincipalName)  |  Enterprise Voice: $($user.EnterpriseVoiceEnabled)"
    $script:TargetInfoLabel.ForeColor=$script:C.Green
    Show-TargetConfiguration $user
    Set-Status "Target configuration refreshed."
}

# ---------------------------------------------------------------------
# PHONE NUMBER SCANNER
# ---------------------------------------------------------------------
function Get-PhoneNumberAssignment {
    param([string]$PhoneNumber)
    try { return Get-CsPhoneNumberAssignment -TelephoneNumber $PhoneNumber -ErrorAction Stop }
    catch { Write-Log "Could not verify $PhoneNumber : $_" "WARN"; return $null }
}
function Get-PhoneNumberOwner {
    param([object]$Assignment)
    if(-not $Assignment -or -not $Assignment.AssignedPstnTargetId){return "Assigned (owner not provided)"}
    $target=[string]$Assignment.AssignedPstnTargetId
    if($script:PhoneOwnerCache.ContainsKey($target)){return $script:PhoneOwnerCache[$target]}
    try {
        $owner=Get-CsOnlineUser -Identity $target -ErrorAction Stop
        if($owner -and $owner.DisplayName){
            $label=[string]$owner.DisplayName
            if($owner.UserPrincipalName){$label += " <$($owner.UserPrincipalName)>"}
            $script:PhoneOwnerCache[$target]=$label
            return $label
        }
    } catch { Write-Log "Could not resolve an assigned phone number owner as a user." "WARN" }
    $script:PhoneOwnerCache[$target]="Assigned object (user details unavailable)"
    return $script:PhoneOwnerCache[$target]
}

function Get-CountryCallingCode {
    param([string]$PhoneNumber)
    $number=Normalize-PhoneNumber $PhoneNumber
    if(-not $number.StartsWith("+")){return ""}
    $codes=@("1","7","20","27","30","31","32","33","34","36","39","40","41","43","44","45","46","47","48","49","51","52","53","54","55","56","57","58","60","61","62","63","64","65","66","81","82","84","86","90","91","92","93","94","95","98","211","212","213","216","218","220","221","222","223","224","225","226","227","228","229","230","231","232","233","234","235","236","237","238","239","240","241","242","243","244","245","246","248","249","250","251","252","253","254","255","256","257","258","260","261","262","263","264","265","266","267","268","269","290","291","297","298","299","350","351","352","353","354","355","356","357","358","359","370","371","372","373","374","375","376","377","378","380","381","382","383","385","386","387","389","420","421","423","500","501","502","503","504","505","506","507","508","509","590","591","592","593","594","595","596","597","598","599","670","672","673","674","675","676","677","678","679","680","681","682","683","685","686","687","688","689","690","691","692","800","808","850","852","853","855","856","870","878","880","881","882","883","886","888","960","961","962","963","964","965","966","967","968","970","971","972","973","974","975","976","977","979","991","992","993","994","995","996","998")
    foreach($code in ($codes | Sort-Object { $_.Length } -Descending)){if($number.StartsWith("+$code")){return "+$code"}}
    return ""
}
function Get-PhoneNumberState {
    param([object]$Assignment)
    if(-not $Assignment){return [pscustomobject]@{State="Unverified";Owner="";Details="No assignment record returned / query failed"}}
    $status=[string]$Assignment.PstnAssignmentStatus
    $target=[string]$Assignment.AssignedPstnTargetId
    if($status -eq "Unassigned"){return [pscustomobject]@{State="Available";Owner="";Details=$status}}
    if($status -eq "UserAssigned" -or $target){return [pscustomobject]@{State="Assigned";Owner=(Get-PhoneNumberOwner $Assignment);Details=$status}}
    return [pscustomobject]@{State="Other / Unverified";Owner="";Details=$(if($status){$status}else{"Unknown status"})}
}
function Update-ScanSummary {
    $total=$script:ScanResults.Count
    $assigned=@($script:ScanResults | Where-Object State -eq "Assigned").Count
    $available=@($script:ScanResults | Where-Object State -eq "Available").Count
    $script:ScanTotalLabel.Text="Total: $total"
    $script:ScanAssignedLabel.Text="Assigned: $assigned"
    $script:ScanAvailableLabel.Text="Available: $available"
    $script:ScanOtherLabel.Text="Other / Unverified: $($total-$assigned-$available)"
}
function Add-ScanGridRow {
    param([object]$Result)
    if(-not $script:ShowAllNumbersCheck.Checked -and $Result.State -ne "Available"){return}
    $i=$script:ScanGrid.Rows.Add($Result.Number,$Result.State,$Result.Owner,$Result.Details)
    switch($Result.State) {
        "Available" {$script:ScanGrid.Rows[$i].DefaultCellStyle.ForeColor=$script:C.Green}
        "Assigned" {$script:ScanGrid.Rows[$i].DefaultCellStyle.ForeColor=$script:C.Red}
        default {$script:ScanGrid.Rows[$i].DefaultCellStyle.ForeColor=$script:C.Orange}
    }
}
function Refresh-ScanGrid {
    $script:ScanGrid.Rows.Clear()
    foreach($r in $script:ScanResults){Add-ScanGridRow $r}
    Update-ScanSummary
}
function Scan-PhoneNumberRange {
    param([string]$BaseNumber,[long]$StartSuffix=0,[long]$EndSuffix=99)
    if(-not (Require-TeamsConnection)){return}
    $prefix=Normalize-PhoneNumber $BaseNumber
    if([string]::IsNullOrWhiteSpace($prefix) -or $prefix -notmatch "^\+?\d+$"){Show-Message "Enter a valid numeric prefix or country code, e.g. +212." "Invalid Prefix" "Warning";return}
    if($StartSuffix -lt 0 -or $EndSuffix -lt $StartSuffix){Show-Message "Enter a valid numeric start and end suffix." "Invalid Range" "Warning";return}
    $count=$EndSuffix-$StartSuffix+1
    if($count -gt 5000){Show-Message "This range contains $count numbers. The maximum per scan is 5,000 to avoid excessive Teams requests. Narrow the range and run additional scans." "Range Too Large" "Warning";return}
    if($count -gt 500 -and -not (Confirm-Action "You are about to query $count numbers in Microsoft Teams. This can take some time. Continue?" "Confirm Large Scan")){return}
    $script:ScanCancelled=$false; $script:ScanResults.Clear(); $script:ScanGrid.Rows.Clear()
    $width=[Math]::Max(2,([string]$EndSuffix).Length)
    $script:ScanProgress.Minimum=0; $script:ScanProgress.Maximum=[int]$count; $script:ScanProgress.Value=0; $script:ScanProgress.Visible=$true
    $script:ScanButton.Enabled=$false; $script:ScanCustomButton.Enabled=$false; $script:TenantInventoryButton.Enabled=$false; $script:CancelScanButton.Enabled=$true
    Write-Log "Scanning $prefix$($StartSuffix.ToString("D$width")) to $prefix$($EndSuffix.ToString("D$width")) ($count numbers)"
    try {
        for($i=$StartSuffix;$i -le $EndSuffix;$i++){
            [Windows.Forms.Application]::DoEvents(); if($script:ScanCancelled){break}
            $number="$prefix$($i.ToString("D$width"))"; $position=[int]($i-$StartSuffix+1)
            $script:ScanProgress.Value=$position; $script:ScanProgressLabel.Text="Checking $number ($position of $count)"; Set-Status "Checking $number..."
            $assignment=Get-PhoneNumberAssignment $number; $state=Get-PhoneNumberState $assignment
            $result=[pscustomobject]@{Number=$number;State=$state.State;Owner=$state.Owner;Details=$state.Details}
            $script:ScanResults.Add($result); Add-ScanGridRow $result
            if($state.State -eq "Available"){Write-Log "$number - AVAILABLE"} elseif($state.State -eq "Assigned"){Write-Log "$number - ASSIGNED to $($state.Owner)"} else{Write-Log "$number - $($state.State)" "WARN"}
        }
    } finally {
        $script:ScanProgress.Visible=$false; $script:ScanButton.Enabled=$true; $script:ScanCustomButton.Enabled=$true; $script:TenantInventoryButton.Enabled=$true; $script:CancelScanButton.Enabled=$false
        Update-ScanSummary
        if($script:ScanCancelled){Set-Status "Scan cancelled."; $script:ScanProgressLabel.Text="Scan cancelled."; Write-Log "Scan cancelled after $($script:ScanResults.Count) checks." "WARN"} else {Set-Status "Scan complete."; $script:ScanProgressLabel.Text="Scan complete."; Write-Log "Scan complete. Total: $($script:ScanResults.Count)"}
    }
}

function Complete-TenantInventory {
    param([string]$Message,[bool]$IsError=$false)
    if($script:InventoryTimer){$script:InventoryTimer.Stop()}
    $script:ScanProgress.Style=[Windows.Forms.ProgressBarStyle]::Blocks
    $script:ScanProgress.Visible=$false
    $script:ScanButton.Enabled=$true;$script:ScanCustomButton.Enabled=$true
    $script:TenantInventoryButton.Enabled=$true;$script:CancelScanButton.Enabled=$false
    Update-ScanSummary
    $script:ScanProgressLabel.Text=$Message
    if($IsError){Set-Status "Tenant inventory failed.";Write-Log $Message "ERROR";Show-Message $Message "Inventory Error" "Error"}
    elseif($script:ScanCancelled){Set-Status "Inventory load cancelled.";Write-Log $Message "WARN"}
    else{Set-Status "Tenant inventory loaded.";Write-Log $Message}
    $script:InventoryState=$null
}

function Invoke-TenantInventoryTick {
    if(-not $script:InventoryState){if($script:InventoryTimer){$script:InventoryTimer.Stop()};return}
    if($script:ScanCancelled){
        Complete-TenantInventory "Cancelled after loading $($script:InventoryState.Loaded) numbers."
        return
    }
    try {
        $state=$script:InventoryState
        if(-not $state.HasPage -or $state.PageIndex -ge $state.Page.Count){
            if($state.HasPage){
                if($state.Page.Count -gt 0){$state.Skip += $state.Page.Count}
                if($state.Page.Count -lt 100){
                    Complete-TenantInventory "Loaded $($state.Loaded) tenant numbers beginning with $($state.Prefix)."
                    return
                }
            }
            $script:ScanProgressLabel.Text="Requesting next Teams page (loaded $($state.Loaded))..."
            Set-Status "Loading next tenant inventory page..."
            $state.Page=@(Get-CsPhoneNumberAssignment -TelephoneNumberStartsWith $state.Prefix -Skip $state.Skip -Top 100 -ErrorAction Stop)
            $state.PageIndex=0;$state.HasPage=$true
            if($state.Page.Count -eq 0){
                Complete-TenantInventory "Loaded $($state.Loaded) tenant numbers beginning with $($state.Prefix)."
                return
            }
        }
        $a=$state.Page[$state.PageIndex]
        $state.PageIndex++
        $number=[string]$a.TelephoneNumber;$status=[string]$a.PstnAssignmentStatus;$target=[string]$a.AssignedPstnTargetId
        if($status -eq "Unassigned"){$rowState="Available";$owner=""}
        elseif($target -or $status -match "Assigned"){$rowState="Assigned";$owner=Get-PhoneNumberOwner $a}
        else{$rowState="Other / Unverified";$owner=""}
        $detail="Status: $status | Type: $($a.NumberType) | Country: $($a.IsoCountryCode)"
        $item=[pscustomobject]@{Number=$number;State=$rowState;Owner=$owner;Details=$detail;NumberType=[string]$a.NumberType;Country=[string]$a.IsoCountryCode}
        $script:ScanResults.Add($item);Add-ScanGridRow $item;$state.Loaded++
        if(($state.Loaded % 10) -eq 0){Update-ScanSummary}
        $script:ScanProgressLabel.Text="Loaded $($state.Loaded) tenant numbers...";Set-Status "Loaded $($state.Loaded) tenant numbers..."
    } catch {
        Complete-TenantInventory "Could not load the tenant number inventory: $($_.Exception.Message)" $true
    }
}

function Start-TenantNumberInventory {
    if(-not (Require-TeamsConnection)){return}
    $prefix=Normalize-PhoneNumber $script:CountryCodeBox.Text
    if(-not $prefix -or $prefix -notmatch "^\+?\d+$"){Show-Message "Enter a valid country code or number prefix, for example +212." "Prefix Required" "Warning";return}
    if(-not (Confirm-Action ("Load phone numbers already present in this Teams tenant that start with $prefix?" + [Environment]::NewLine + "The inventory is loaded in small pages. This does not enumerate unallocated numbers outside your tenant.") "Confirm Tenant Inventory")){return}
    $script:ScanCancelled=$false;$script:ScanResults.Clear();$script:ScanGrid.Rows.Clear()
    $script:ScanButton.Enabled=$false;$script:ScanCustomButton.Enabled=$false
    $script:TenantInventoryButton.Enabled=$false;$script:CancelScanButton.Enabled=$true
    $script:ScanProgress.Style=[Windows.Forms.ProgressBarStyle]::Marquee;$script:ScanProgress.Visible=$true
    $script:ScanProgressLabel.Text="Starting tenant inventory...";Set-Status "Starting tenant inventory...";Write-Log "Starting tenant phone number inventory for prefix $prefix"
    $script:InventoryState=[pscustomobject]@{Prefix=$prefix;Skip=0;Page=@();PageIndex=0;Loaded=0;HasPage=$false}
    if(-not $script:InventoryTimer){
        $script:InventoryTimer=New-Object Windows.Forms.Timer
        $script:InventoryTimer.Interval=35
        $script:InventoryTimer.Add_Tick({Invoke-TenantInventoryTick})
    }
    $script:InventoryTimer.Start()
}
function Recheck-UnverifiedNumbers {
    if(-not (Require-TeamsConnection)){return}
    $pending=@($script:ScanResults | Where-Object {$_.State -notin @("Available","Assigned")})
    if($pending.Count -eq 0){
        Show-Message "There are no unverified numbers to recheck." "Recheck Numbers"
        return
    }

    $script:ScanCancelled=$false
    $script:RecheckScanButton.Enabled=$false
    $script:ScanProgress.Visible=$true
    $script:ScanProgress.Minimum=0
    $script:ScanProgress.Maximum=$pending.Count
    $script:ScanProgress.Value=0
    $updated=0
    $stillUnverified=0
    try {
        for($i=0;$i -lt $pending.Count;$i++){
            [Windows.Forms.Application]::DoEvents()
            if($script:ScanCancelled){break}
            $item=$pending[$i]
            $script:ScanProgress.Value=$i+1
            $script:ScanProgressLabel.Text="Rechecking $($item.Number) ($($i+1) of $($pending.Count))"
            Set-Status "Rechecking $($item.Number)..."

            $assignment=$null
            # Retry transient empty responses once; never assume an empty response means available.
            for($attempt=1;$attempt -le 2;$attempt++){
                $assignment=Get-PhoneNumberAssignment $item.Number
                if($assignment){break}
                if($attempt -lt 2){Start-Sleep -Milliseconds 700}
            }

            $state=Get-PhoneNumberState $assignment
            $item.State=$state.State
            $item.Owner=$state.Owner
            $item.Details=$state.Details
            if($state.State -eq "Available"){$updated++;Write-Log "$($item.Number) confirmed Unassigned on recheck."}
            elseif($state.State -eq "Assigned"){Write-Log "$($item.Number) is assigned on recheck." "WARN"}
            else{$stillUnverified++;Write-Log "$($item.Number) remains unverified after retry." "WARN"}
        }
    } finally {
        $script:ScanProgress.Visible=$false
        $script:RecheckScanButton.Enabled=$true
        Refresh-ScanGrid
        $script:ScanProgressLabel.Text="Recheck complete: $updated confirmed available; $stillUnverified still unverified."
        Set-Status "Recheck complete."
    }
    Show-Message ("Recheck completed." + [Environment]::NewLine + [Environment]::NewLine + "Newly confirmed available: $updated" + [Environment]::NewLine + "Still unverified: $stillUnverified" + [Environment]::NewLine + [Environment]::NewLine + "Numbers are only marked available when Teams explicitly returns Unassigned.") "Recheck Results"
}

function Export-ScanResults {
    if($script:ScanResults.Count -eq 0){Show-Message "There are no scan results to export.";return}
    $dialog=New-Object Windows.Forms.SaveFileDialog
    $dialog.Filter="CSV files (*.csv)|*.csv|Text files (*.txt)|*.txt"
    $dialog.FileName="DFDS_PhoneNumberScan_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if($dialog.ShowDialog() -ne [Windows.Forms.DialogResult]::OK){return}
    try {
        if($dialog.FileName.EndsWith(".txt")){$script:ScanResults | Format-Table Number,State,Owner,Details -AutoSize | Out-String | Set-Content -Path $dialog.FileName -Encoding utf8}
        else {$script:ScanResults | Export-Csv -Path $dialog.FileName -NoTypeInformation -Encoding utf8}
        Write-Log "Scan results exported to $($dialog.FileName)"; Show-Message "Export completed:`n$($dialog.FileName)"
    } catch {Show-Message "Export failed:`n$_" "Export Error" "Error"}
}

# ---------------------------------------------------------------------
# PHONE NUMBER ASSIGNMENT
# ---------------------------------------------------------------------

function Assign-PhoneNumber {
    param([switch]$SkipConfirmation)

    if (-not (Require-TeamsConnection)) { return $false }

    $target = Get-TargetIdentity
    $number = Normalize-PhoneNumber $script:PhoneNumberBox.Text

    if (-not $target) {
        Show-Message "Fetch a valid target user first." "Target Required" "Warning"
        return $false
    }

    if (-not $number) {
        Show-Message "Enter or select a phone number." "Number Required" "Warning"
        return $false
    }

    # Always retrieve the actual number type from Teams.
    try {
        $assignment = Get-CsPhoneNumberAssignment -TelephoneNumber $number -ErrorAction Stop
    }
    catch {
        Write-Log "Could not verify number $number : $_" "ERROR"
        Show-Message "Could not verify this number. Nothing was changed." "Verification Failed" "Error"
        return $false
    }

    if (-not $assignment -or [string]$assignment.PstnAssignmentStatus -ne "Unassigned") {
        Write-Log "Assignment blocked: $number is not confirmed as Unassigned." "WARN"
        Show-Message "Teams did not confirm that this number is Unassigned." "Number Not Available" "Warning"
        return $false
    }

    # Use NumberType returned by Teams, not the GUI dropdown.
    $numberType = [string]$assignment.NumberType

    if ($numberType -notin @("CallingPlan", "OperatorConnect", "DirectRouting")) {
        Write-Log "Unsupported or missing number type: $numberType" "ERROR"
        Show-Message "Teams returned an unsupported number type: $numberType" "Invalid Number Type" "Error"
        return $false
    }

    # Update the dropdown to reflect the detected type.
    if ($script:NumberTypeCombo.Items.Contains($numberType)) {
        $script:NumberTypeCombo.SelectedItem = $numberType
    }

    if (-not $SkipConfirmation -and -not (Confirm-Action "Assign this number?`n`nTarget: $target`nNumber: $number`nDetected type: $numberType" "Confirm Phone Number Assignment")) {
        return $false
    }

    try {
        Set-Status "Assigning phone number..."

        $setCommand = Get-Command Set-CsPhoneNumberAssignment -ErrorAction Stop

        $numberParameter = $null
        if ($setCommand.Parameters.ContainsKey("PhoneNumber")) {
            $numberParameter = "PhoneNumber"
        }
        elseif ($setCommand.Parameters.ContainsKey("TelephoneNumber")) {
            $numberParameter = "TelephoneNumber"
        }

        $typeParameter = $null
        if ($setCommand.Parameters.ContainsKey("PhoneNumberType")) {
            $typeParameter = "PhoneNumberType"
        }
        elseif ($setCommand.Parameters.ContainsKey("NumberType")) {
            $typeParameter = "NumberType"
        }

        if (-not $numberParameter -or -not $typeParameter -or -not $setCommand.Parameters.ContainsKey("Identity")) {
            throw "Required parameters not found. Check Get-Command Set-CsPhoneNumberAssignment -Syntax."
        }

        $params = @{
            Identity    = $target
            ErrorAction = "Stop"
        }

        $params[$numberParameter] = $number
        $params[$typeParameter] = $numberType

        Set-CsPhoneNumberAssignment @params

        Write-Log "Successfully assigned $number to $target using number type $numberType."
        return $true
    }
    catch {
        Write-Log "Phone number assignment failed: $_" "ERROR"
        return $false
    }
}


# ---------------------------------------------------------------------
# CALL QUEUES
# ---------------------------------------------------------------------
function Load-CallQueues {
    if(-not (Require-TeamsConnection)){return}
    try {
        Set-Status "Loading Call Queues..."
        $script:QueueData=@(Get-CsCallQueue -ErrorAction Stop)
        $script:SelectedQueueIds.Clear()
        Refresh-QueueList
        $script:QueueCountLabel.Text="$($script:QueueData.Count) Call Queues loaded"
        Write-Log "Loaded $($script:QueueData.Count) Call Queues."; Set-Status "Call Queues loaded."
    } catch {Write-Log "Failed to load Call Queues: $_" "ERROR";Show-Message "Could not load Call Queues:`n$_" "Call Queue Error" "Error"}
}
function Refresh-QueueList {
    if(-not $script:QueueList){return}
    $search=$script:QueueSearchBox.Text.Trim().ToLowerInvariant()
    $script:QueueUpdating=$true
    $script:QueueList.BeginUpdate(); $script:QueueList.Items.Clear()
    foreach($q in $script:QueueData) {
        $name=if($q.Name){[string]$q.Name}else{[string]$q.Identity}
        if(-not $search -or $name.ToLowerInvariant().Contains($search)) {
            $item=[pscustomobject]@{Name=$name;Identity=[string]$q.Identity;Queue=$q}
            $idx=$script:QueueList.Items.Add($item)
            if($script:SelectedQueueIds.Contains([string]$q.Identity)){$script:QueueList.SetItemChecked($idx,$true)}
        }
    }
    $script:QueueList.DisplayMember="Name"
    $script:QueueList.EndUpdate(); $script:QueueUpdating=$false
}
function Update-QueueSelectionFromList {
    if($script:QueueUpdating){return}
    for($i=0;$i -lt $script:QueueList.Items.Count;$i++) {
        $item=$script:QueueList.Items[$i]; $id=[string]$item.Identity
        if($script:QueueList.GetItemChecked($i)){[void]$script:SelectedQueueIds.Add($id)}
        else{[void]$script:SelectedQueueIds.Remove($id)}
    }
}
function Get-CallQueueTargetObjectId {
    param([object]$User)
    # Call Queue Users expects Entra user object IDs (GUIDs). Do not pass a
    # UPN or an arbitrary identity string to Set-CsCallQueue.
    foreach($candidate in @($User.ObjectId,$User.Identity)) {
        $parsed=[guid]::Empty
        if($candidate -and [guid]::TryParse([string]$candidate,[ref]$parsed)){return $parsed.ToString()}
    }
    try {
        $aad=Get-CsOnlineUser -Identity $User.UserPrincipalName -ErrorAction Stop
        foreach($candidate in @($aad.ObjectId,$aad.Identity)) {
            $parsed=[guid]::Empty
            if($candidate -and [guid]::TryParse([string]$candidate,[ref]$parsed)){return $parsed.ToString()}
        }
    } catch {}
    return $null
}
function Add-TargetToSelectedQueues {
    param([switch]$SkipConfirmation)
    if(-not (Require-TeamsConnection)){return [pscustomobject]@{Success=0;Failed=0;Skipped=0}}
    Update-QueueSelectionFromList
    $targetIdentity=$script:QueueTargetBox.Text.Trim()
    if(-not $targetIdentity){$targetIdentity=$script:TargetUserBox.Text.Trim()}
    if(-not $targetIdentity){Show-Message "Enter the target user UPN first." "Target Required" "Warning";return [pscustomobject]@{Success=0;Failed=0;Skipped=0}}
    if($script:SelectedQueueIds.Count -eq 0){Show-Message "Select at least one Call Queue." "No Queues Selected" "Warning";return [pscustomobject]@{Success=0;Failed=0;Skipped=0}}
    $targetUser=Get-UserInfo $targetIdentity
    if(-not $targetUser){Show-Message "Could not find the target user." "User Not Found" "Error";return [pscustomobject]@{Success=0;Failed=0;Skipped=0}}
    $objectId=Get-CallQueueTargetObjectId $targetUser
    if(-not $objectId){Show-Message "Could not resolve a GUID Entra object ID for this user. No queues were changed." "Missing Object ID" "Error";return [pscustomobject]@{Success=0;Failed=0;Skipped=0}}
    $queueNames=@(foreach($id in $script:SelectedQueueIds){$q=$script:QueueData | Where-Object {[string]$_.Identity -eq [string]$id} | Select-Object -First 1;if($q){if($q.Name){$q.Name}else{$id}}else{$id}})
    if(-not $SkipConfirmation -and -not (Confirm-Action "Add $targetIdentity to the following Call Queues?`n`n$($queueNames -join "`n")`n`nExisting members will be preserved." "Confirm Call Queue Changes")){return [pscustomobject]@{Success=0;Failed=0;Skipped=0}}
    $success=0;$failed=0;$skipped=0
    foreach($queueId in @($script:SelectedQueueIds)) {
        try {
            $queue=Get-CsCallQueue -Identity $queueId -ErrorAction Stop
            $existing=@($queue.Users | ForEach-Object {[string]$_} | Where-Object {-not [string]::IsNullOrWhiteSpace($_)})
            if($existing -contains $objectId){Write-Log "$($queue.Name): target is already a member. Skipping."; $skipped++;continue}
            $newUsers=@($existing + $objectId | Select-Object -Unique)
            if($newUsers.Count -lt 1){throw "Refusing to submit an empty Users list."}
            Set-CsCallQueue -Identity $queueId -Users $newUsers -ErrorAction Stop
            Write-Log "Added $targetIdentity to Call Queue '$($queue.Name)'."; $success++
        } catch {Write-Log "Failed to update Call Queue $queueId : $_" "ERROR";$failed++}
    }
    return [pscustomobject]@{Success=$success;Failed=$failed;Skipped=$skipped}
}

# ---------------------------------------------------------------------
# APPLY ALL
# ---------------------------------------------------------------------
function Apply-AllSettings {
    if(-not (Require-TeamsConnection)){return}
    $identity=Get-TargetIdentity
    if(-not $identity){Show-Message "Fetch a valid target user first." "Target Required" "Warning";return}
    Update-QueueSelectionFromList
    $includePhone=$script:IncludePhoneCheck.Checked
    $includeQueues=$script:IncludeQueuesCheck.Checked
    $number=Normalize-PhoneNumber $script:PhoneNumberBox.Text
    if($includePhone) {
        if(-not $number){Show-Message "Phone number assignment is selected, but no phone number is entered." "Missing Number" "Warning";return}
        if($script:NumberTypeCombo.Text.Trim() -notin @("CallingPlan","OperatorConnect","DirectRouting")){Show-Message "Select a valid phone number type." "Number Type Required" "Warning";return}
    }
    if($includeQueues -and $script:SelectedQueueIds.Count -eq 0){Show-Message "Call Queue inclusion is selected, but no queues are selected. Select queues or untick the Call Queue option." "No Queues Selected" "Warning";return}
    $policyNames=@(foreach($d in $script:PolicyDefinitions){$v=$script:PolicyControls[$d.Key].Text.Trim();if($v){"$($d.Label): $v"}})
    $summary="Target: $identity`n`nPolicies:`n$($policyNames -join "`n")"
    if($includePhone){$summary+="`n`nPhone: $number ($($script:NumberTypeCombo.Text))"}
    else{$summary+="`n`nPhone assignment: excluded"}
    if($includeQueues){$summary+="`n`nCall Queues: $($script:SelectedQueueIds.Count) selected"}
    else{$summary+="`n`nCall Queues: excluded"}
    $summary+="`n`nContinue?"
    if(-not (Confirm-Action $summary "Confirm Apply All Settings")){return}

    $policyResult=Apply-UserPolicies -Identity $identity
    $phoneOK=$null
    if($includePhone){$phoneOK=Assign-PhoneNumber -SkipConfirmation}
    $queueResult=$null
    if($includeQueues){$queueResult=Add-TargetToSelectedQueues -SkipConfirmation}

    $report=@(
        "Apply All operation finished.",
        "Policies: $($policyResult.Success) succeeded, $($policyResult.Failed) failed."
    )
    if($includePhone){$report+= "Phone assignment: $(if($phoneOK){'command succeeded'}else{'failed or blocked; check log'})"}
    if($includeQueues){$report+= "Call Queues: $($queueResult.Success) added, $($queueResult.Skipped) already members, $($queueResult.Failed) failed."}
    Write-Log ($report -join " ")
    Set-Status "Apply All operation completed. Review Activity Log."
    Refresh-TargetConfiguration
    Show-Message ($report -join "`n") "Apply All Results" "Information"
}

# =====================================================================
# MAIN FORM
# =====================================================================
$form=New-Object Windows.Forms.Form
$form.Text="DFDS | Teams Voice Provisioning"
$form.Size=[Drawing.Size]::new(1180,960)
$form.MinimumSize=[Drawing.Size]::new(1050,820)
$form.StartPosition="CenterScreen"
$form.BackColor=$script:C.Background
$form.Font=[Drawing.Font]::new("Segoe UI",9)
$form.AutoScaleMode=[Windows.Forms.AutoScaleMode]::Dpi

$root=New-Object Windows.Forms.TableLayoutPanel
$root.Dock=[Windows.Forms.DockStyle]::Fill; $root.ColumnCount=1; $root.RowCount=4
$root.Margin=[Windows.Forms.Padding]::Empty; $root.Padding=[Windows.Forms.Padding]::Empty
[void]$root.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new([Windows.Forms.SizeType]::Percent,100))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,76))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,78))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Percent,100))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,25))
$form.Controls.Add($root)

# Header
$header=New-Object Windows.Forms.Panel
$header.Dock=[Windows.Forms.DockStyle]::Fill; $header.BackColor=$script:C.Navy
$root.Controls.Add($header,0,0)
$ht=New-Label "DFDS  |  Teams Voice Provisioning" 22 10 800 34 $true
$ht.Font=[Drawing.Font]::new("Segoe UI",17,[Drawing.FontStyle]::Bold);$ht.ForeColor=[Drawing.Color]::White
$header.Controls.Add($ht)
$hs=New-Label "Reference-based configuration  •  Phone number management  •  Call Queues" 24 46 900 20
$hs.ForeColor=[Drawing.Color]::FromArgb(225,239,249);$header.Controls.Add($hs)

# Live theme selector
$themeLabel=New-Label "THEME" 905 13 55 20 $true
$themeLabel.ForeColor=[Drawing.Color]::FromArgb(225,239,249)
$header.Controls.Add($themeLabel)
$themePicker=New-Object Windows.Forms.ComboBox
$themePicker.Location=[Drawing.Point]::new(960,10);$themePicker.Size=[Drawing.Size]::new(190,28)
$themePicker.DropDownStyle=[Windows.Forms.ComboBoxStyle]::DropDownList
$themePicker.Font=[Drawing.Font]::new("Segoe UI",9)
foreach($themeName in $script:ThemePalettes.Keys){[void]$themePicker.Items.Add($themeName)}
$themePicker.SelectedItem=$script:ActiveTheme
$header.Controls.Add($themePicker)

# Connection bar
$cp=New-Object Windows.Forms.Panel
$cp.Dock=[Windows.Forms.DockStyle]::Fill;$cp.BackColor=[Drawing.Color]::White
$cp.Padding=[Windows.Forms.Padding]::new(15,8,15,5);$root.Controls.Add($cp,0,1)
$cp.Controls.Add((New-Label "Admin UPN" 15 9 85))
$script:AdminUpnBox=New-TextBox 105 6 250 "azadm@dfds.com";$cp.Controls.Add($script:AdminUpnBox)
$script:DeviceAuthCheck=New-Object Windows.Forms.CheckBox
$script:DeviceAuthCheck.Text="Device Authentication";$script:DeviceAuthCheck.Location=[Drawing.Point]::new(370,9)
$script:DeviceAuthCheck.Size=[Drawing.Size]::new(175,24);$script:DeviceAuthCheck.Checked=$true;$cp.Controls.Add($script:DeviceAuthCheck)
$script:ConnectButton=New-Button "Connect" 555 5 110 32;$cp.Controls.Add($script:ConnectButton)
$script:ConnectionStatus=New-Label "● Not connected" 685 9 160 24 $true
$script:ConnectionStatus.ForeColor=$script:C.Red;$cp.Controls.Add($script:ConnectionStatus)
$script:ConnectionInfo=New-Label "Checking existing Teams session..." 15 42 850 20
$script:ConnectionInfo.ForeColor=$script:C.Muted;$cp.Controls.Add($script:ConnectionInfo)

# Tabs
$tabs=New-Object Windows.Forms.TabControl
$tabs.Dock=[Windows.Forms.DockStyle]::Fill;$tabs.Font=[Drawing.Font]::new("Segoe UI",9);$root.Controls.Add($tabs,0,2)
$provisionTab=New-Object Windows.Forms.TabPage;$provisionTab.Text="User Provisioning";$provisionTab.BackColor=$script:C.Background;$provisionTab.AutoScroll=$true;[void]$tabs.TabPages.Add($provisionTab)
$scannerTab=New-Object Windows.Forms.TabPage;$scannerTab.Text="Phone Number Scanner";$scannerTab.BackColor=$script:C.Background;$scannerTab.AutoScroll=$true;[void]$tabs.TabPages.Add($scannerTab)
$queueTab=New-Object Windows.Forms.TabPage;$queueTab.Text="Call Queues";$queueTab.BackColor=$script:C.Background;$queueTab.AutoScroll=$true;[void]$tabs.TabPages.Add($queueTab)

# Provisioning: reference
$refGroup=New-Group "1. REFERENCE USER  -  Fetch the user whose voice configuration you want to copy" 15 15 1100 105
$provisionTab.Controls.Add($refGroup)
$refGroup.Controls.Add((New-Label "Reference UPN" 18 34 105))
$script:ReferenceUserBox=New-TextBox 130 30 400;$refGroup.Controls.Add($script:ReferenceUserBox)
$script:FetchReferenceButton=New-Button "Fetch Reference" 545 28 150 32;$script:FetchReferenceButton.Enabled=$false;$refGroup.Controls.Add($script:FetchReferenceButton)
$script:ReferenceInfoLabel=New-Label "No reference user loaded. Enter a UPN and click Fetch Reference." 18 69 1050 22
$script:ReferenceInfoLabel.ForeColor=$script:C.Muted;$refGroup.Controls.Add($script:ReferenceInfoLabel)

# Provisioning: target and current configuration
$targetGroup=New-Group "2. TARGET USER  -  Current configuration is shown below after fetching" 15 130 1100 155
$provisionTab.Controls.Add($targetGroup)
$targetGroup.Controls.Add((New-Label "Target UPN" 18 34 105))
$script:TargetUserBox=New-TextBox 130 30 400;$targetGroup.Controls.Add($script:TargetUserBox)
$script:FetchTargetButton=New-Button "Fetch Target" 545 28 135 32;$script:FetchTargetButton.Enabled=$false;$targetGroup.Controls.Add($script:FetchTargetButton)
$script:RefreshTargetConfigButton=New-Button "Refresh Configuration" 690 28 190 32
$script:RefreshTargetConfigButton.Enabled=$false;$targetGroup.Controls.Add($script:RefreshTargetConfigButton)
$script:TargetInfoLabel=New-Label "No target user loaded." 18 65 1050 22
$script:TargetInfoLabel.ForeColor=$script:C.Muted;$targetGroup.Controls.Add($script:TargetInfoLabel)
$script:TargetConfigBox=New-Object Windows.Forms.TextBox
$script:TargetConfigBox.Location=[Drawing.Point]::new(18,91);$script:TargetConfigBox.Size=[Drawing.Size]::new(1060,53)
$script:TargetConfigBox.Multiline=$true;$script:TargetConfigBox.ReadOnly=$true;$script:TargetConfigBox.ScrollBars="Vertical"
$script:TargetConfigBox.Font=[Drawing.Font]::new("Consolas",8.5);$script:TargetConfigBox.BackColor=[Drawing.Color]::FromArgb(240,243,246)
$targetGroup.Controls.Add($script:TargetConfigBox)

# Policies
$policyGroup=New-Group "3. VOICE POLICIES  -  Values are copied from the reference user and can be edited" 15 300 1100 300
$provisionTab.Controls.Add($policyGroup)
$pi=0
foreach($d in $script:PolicyDefinitions) {
    $column=if($pi -lt 3){0}else{1};$row=if($column -eq 0){$pi}else{$pi-3}
    $x=if($column -eq 0){20}else{555};$y=32+($row*53)
    $policyGroup.Controls.Add((New-Label $d.Label $x $y 230))
    $combo=New-Combo ($x+230) ($y-3) 300;$policyGroup.Controls.Add($combo);$script:PolicyControls[$d.Key]=$combo
    $pi++
}
$script:EnterpriseVoiceCheck=New-Object Windows.Forms.CheckBox
$script:EnterpriseVoiceCheck.Text="Reference has Enterprise Voice enabled (informational)"
$script:EnterpriseVoiceCheck.Location=[Drawing.Point]::new(20,205);$script:EnterpriseVoiceCheck.Size=[Drawing.Size]::new(400,25)
$script:EnterpriseVoiceCheck.Enabled=$false;$policyGroup.Controls.Add($script:EnterpriseVoiceCheck)
$script:ApplyPoliciesButton=New-Button "Apply Voice Policies" 20 245 200 35 $script:C.Blue;$policyGroup.Controls.Add($script:ApplyPoliciesButton)
$script:ApplyAllButton=New-Button "Apply All Settings" 235 245 200 35 $script:C.Green;$policyGroup.Controls.Add($script:ApplyAllButton)
$script:IncludePhoneCheck=New-Object Windows.Forms.CheckBox
$script:IncludePhoneCheck.Text="Include phone assignment";$script:IncludePhoneCheck.Location=[Drawing.Point]::new(455,250)
$script:IncludePhoneCheck.Size=[Drawing.Size]::new(190,25);$script:IncludePhoneCheck.Checked=$true;$policyGroup.Controls.Add($script:IncludePhoneCheck)
$script:IncludeQueuesCheck=New-Object Windows.Forms.CheckBox
$script:IncludeQueuesCheck.Text="Include selected Call Queues";$script:IncludeQueuesCheck.Location=[Drawing.Point]::new(665,250)
$script:IncludeQueuesCheck.Size=[Drawing.Size]::new(240,25);$script:IncludeQueuesCheck.Checked=$true;$policyGroup.Controls.Add($script:IncludeQueuesCheck)

# Phone assignment
$phoneGroup=New-Group "4. PHONE NUMBER ASSIGNMENT" 15 615 1100 120;$provisionTab.Controls.Add($phoneGroup)
$phoneGroup.Controls.Add((New-Label "Phone Number" 18 35 100))
$script:PhoneNumberBox=New-TextBox 125 31 260;$phoneGroup.Controls.Add($script:PhoneNumberBox)
$phoneGroup.Controls.Add((New-Label "Number Type" 405 35 85))
$script:NumberTypeCombo=New-Combo 495 31 165
foreach($type in @("CallingPlan","OperatorConnect","DirectRouting")){[void]$script:NumberTypeCombo.Items.Add($type)}
$script:NumberTypeCombo.SelectedItem="DirectRouting";$phoneGroup.Controls.Add($script:NumberTypeCombo)
$script:AssignNumberButton=New-Button "Assign Number" 680 29 145 34 $script:C.Green;$phoneGroup.Controls.Add($script:AssignNumberButton)
$script:OpenScannerButton=New-Button "Open Number Scanner" 845 29 190 34;$phoneGroup.Controls.Add($script:OpenScannerButton)
$script:ReferencePhoneLabel=New-Label "Reference number: not loaded" 18 76 750 20
$script:ReferencePhoneLabel.ForeColor=$script:C.Muted;$phoneGroup.Controls.Add($script:ReferencePhoneLabel)

# Activity log
$logGroup=New-Group "ACTIVITY LOG" 15 750 1100 130;$provisionTab.Controls.Add($logGroup)
$script:LogBox=New-Object Windows.Forms.TextBox
$script:LogBox.Location=[Drawing.Point]::new(12,23);$script:LogBox.Size=[Drawing.Size]::new(1070,95)
$script:LogBox.Multiline=$true;$script:LogBox.ReadOnly=$true;$script:LogBox.ScrollBars="Vertical"
$script:LogBox.BackColor=[Drawing.Color]::FromArgb(250,251,252);$script:LogBox.ForeColor=$script:C.Text
$script:LogBox.Font=[Drawing.Font]::new("Consolas",8.5);$logGroup.Controls.Add($script:LogBox)

# Phone Number Scanner - reference-driven layout
$scannerInfo=New-Label "Start with a reference user. The scanner detects their country calling code and prepares a range; you can also inventory every matching number in your Teams tenant." 18 12 1060 28
$scannerInfo.ForeColor=$script:C.Muted;$scannerTab.Controls.Add($scannerInfo)
$scannerRefGroup=New-Group "1. REFERENCE USER  -  Detect the user's phone number and country calling code" 15 45 1100 105
$scannerTab.Controls.Add($scannerRefGroup)
$scannerRefGroup.Controls.Add((New-Label "Reference UPN" 18 31 105))
$script:ScannerReferenceBox=New-TextBox 130 27 370
$scannerRefGroup.Controls.Add($script:ScannerReferenceBox)
$script:FetchScannerReferenceButton=New-Button "Fetch User & Detect Country" 515 25 205 34
$script:FetchScannerReferenceButton.Enabled=$false;$scannerRefGroup.Controls.Add($script:FetchScannerReferenceButton)
$script:ScannerReferencePhone=New-Label "Phone number: not loaded" 18 69 620 22
$script:ScannerReferencePhone.ForeColor=$script:C.Muted;$scannerRefGroup.Controls.Add($script:ScannerReferencePhone)
$script:ScannerCountryPrefixLabel=New-Label "Detected calling code: —" 660 69 400 22 $true
$script:ScannerCountryPrefixLabel.ForeColor=$script:C.Green;$scannerRefGroup.Controls.Add($script:ScannerCountryPrefixLabel)
$scanOptions=New-Group "2. SEARCH OPTIONS  -  Choose a number range or search the tenant by country code" 15 165 1100 145
$scannerTab.Controls.Add($scanOptions)
$scanOptions.Controls.Add((New-Label "RANGE SEARCH" 18 12 180 22 $true))
$scanOptions.Controls.Add((New-Label "Number prefix" 18 43 105))
$script:ScanBaseBox=New-TextBox 125 39 240
$scanOptions.Controls.Add($script:ScanBaseBox)
$scanOptions.Controls.Add((New-Label "Start" 380 43 45))
$script:ScanStartBox=New-TextBox 425 39 90 "00";$scanOptions.Controls.Add($script:ScanStartBox)
$scanOptions.Controls.Add((New-Label "End" 530 43 40))
$script:ScanEndBox=New-TextBox 570 39 90 "99";$scanOptions.Controls.Add($script:ScanEndBox)
$script:ScanButton=New-Button "Scan Range" 680 37 130 34 $script:C.Green;$scanOptions.Controls.Add($script:ScanButton)
$script:ScanCustomButton=New-Button "Reset Suffixes" 820 37 130 34;$scanOptions.Controls.Add($script:ScanCustomButton)
$scanOptions.Controls.Add((New-Label "TENANT COUNTRY INVENTORY" 18 91 220 22 $true))
$scanOptions.Controls.Add((New-Label "Country code" 245 94 95))
$script:CountryCodeBox=New-TextBox 340 89 150 "+212"
$scanOptions.Controls.Add($script:CountryCodeBox)
$script:TenantInventoryButton=New-Button "Find All Tenant Numbers" 510 87 205 34
$scanOptions.Controls.Add($script:TenantInventoryButton)
$script:CancelScanButton=New-Button "Cancel" 730 87 95 34 $script:C.Red
$script:CancelScanButton.Enabled=$false;$scanOptions.Controls.Add($script:CancelScanButton)
$script:ShowAllNumbersCheck=New-Object Windows.Forms.CheckBox
$script:ShowAllNumbersCheck.Text="Show assigned and unverified numbers"
$script:ShowAllNumbersCheck.Location=[Drawing.Point]::new(845,92);$script:ShowAllNumbersCheck.Size=[Drawing.Size]::new(240,25)
$script:ShowAllNumbersCheck.Checked=$true;$scanOptions.Controls.Add($script:ShowAllNumbersCheck)
$resultsGroup=New-Group "3. RESULTS  -  Assigned numbers show a resolved user name, not an internal ID" 15 325 1100 455
$scannerTab.Controls.Add($resultsGroup)
$script:ScanGrid=New-Object Windows.Forms.DataGridView
$script:ScanGrid.Location=[Drawing.Point]::new(12,25);$script:ScanGrid.Size=[Drawing.Size]::new(1070,320)
$script:ScanGrid.ReadOnly=$true;$script:ScanGrid.AllowUserToAddRows=$false;$script:ScanGrid.AllowUserToDeleteRows=$false
$script:ScanGrid.AllowUserToResizeRows=$false;$script:ScanGrid.MultiSelect=$true
$script:ScanGrid.SelectionMode=[Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$script:ScanGrid.ClipboardCopyMode=[Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText
$script:ScanGrid.AutoSizeColumnsMode=[Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
$script:ScanGrid.RowHeadersVisible=$false;$script:ScanGrid.BackgroundColor=[Drawing.Color]::White
$script:ScanGrid.BorderStyle=[Windows.Forms.BorderStyle]::FixedSingle;$script:ScanGrid.EnableHeadersVisualStyles=$false
$script:ScanGrid.ColumnHeadersDefaultCellStyle.BackColor=[Drawing.Color]::FromArgb(230,238,245)
$script:ScanGrid.ColumnHeadersDefaultCellStyle.ForeColor=$script:C.Text
$script:ScanGrid.ColumnHeadersDefaultCellStyle.Font=[Drawing.Font]::new("Segoe UI",9,[Drawing.FontStyle]::Bold)
$script:ScanGrid.DefaultCellStyle.Font=[Drawing.Font]::new("Segoe UI",9);$script:ScanGrid.RowTemplate.Height=25
[void]$script:ScanGrid.Columns.Add("Number","Phone Number");[void]$script:ScanGrid.Columns.Add("State","Status")
[void]$script:ScanGrid.Columns.Add("Owner","Assigned User");[void]$script:ScanGrid.Columns.Add("Details","Assignment Details")
$script:ScanGrid.Columns["Number"].FillWeight=25;$script:ScanGrid.Columns["State"].FillWeight=17
$script:ScanGrid.Columns["Owner"].FillWeight=38;$script:ScanGrid.Columns["Details"].FillWeight=25
$resultsGroup.Controls.Add($script:ScanGrid)
$script:ScanTotalLabel=New-Label "Total: 0" 15 355 120 24 $true;$resultsGroup.Controls.Add($script:ScanTotalLabel)
$script:ScanAssignedLabel=New-Label "Assigned: 0" 145 355 140 24 $true;$script:ScanAssignedLabel.ForeColor=$script:C.Red;$resultsGroup.Controls.Add($script:ScanAssignedLabel)
$script:ScanAvailableLabel=New-Label "Available: 0" 295 355 150 24 $true;$script:ScanAvailableLabel.ForeColor=$script:C.Green;$resultsGroup.Controls.Add($script:ScanAvailableLabel)
$script:ScanOtherLabel=New-Label "Other / Unverified: 0" 455 355 220 24 $true;$script:ScanOtherLabel.ForeColor=$script:C.Orange;$resultsGroup.Controls.Add($script:ScanOtherLabel)
$script:RecheckScanButton=New-Button "Recheck Unverified" 685 350 130 32;$resultsGroup.Controls.Add($script:RecheckScanButton)
$script:ExportScanButton=New-Button "Export Results" 825 350 115 32;$resultsGroup.Controls.Add($script:ExportScanButton)
$script:ClearScanButton=New-Button "Clear Results" 950 350 125 32 ([Drawing.Color]::FromArgb(105,115,125));$resultsGroup.Controls.Add($script:ClearScanButton)
$script:ScanProgress=New-Object Windows.Forms.ProgressBar
$script:ScanProgress.Location=[Drawing.Point]::new(15,395);$script:ScanProgress.Size=[Drawing.Size]::new(1050,18)
$script:ScanProgress.Visible=$false;$resultsGroup.Controls.Add($script:ScanProgress)
$script:ScanProgressLabel=New-Label "Ready." 15 420 1050 20;$script:ScanProgressLabel.ForeColor=$script:C.Muted;$resultsGroup.Controls.Add($script:ScanProgressLabel)

# Call Queues tab - independent workflow
$queueTop=New-Group "CALL QUEUE MANAGEMENT  -  This tab works independently of Apply All Settings" 15 15 1100 110
$queueTab.Controls.Add($queueTop)
$queueTop.Controls.Add((New-Label "Target UPN" 18 35 95))
$script:QueueTargetBox=New-TextBox 120 31 350;$queueTop.Controls.Add($script:QueueTargetBox)
$script:LoadQueuesButton=New-Button "Load Call Queues" 490 29 150 34;$script:LoadQueuesButton.Enabled=$false;$queueTop.Controls.Add($script:LoadQueuesButton)
$script:AddToQueuesButton=New-Button "Add Target to Selected Queues" 655 29 240 34 $script:C.Green;$queueTop.Controls.Add($script:AddToQueuesButton)
$script:QueueCountLabel=New-Label "No Call Queues loaded." 18 75 600 20;$script:QueueCountLabel.ForeColor=$script:C.Muted;$queueTop.Controls.Add($script:QueueCountLabel)
$queueListGroup=New-Group "AVAILABLE CALL QUEUES" 15 140 1100 590;$queueTab.Controls.Add($queueListGroup)
$queueListGroup.Controls.Add((New-Label "Search" 18 32 55))
$script:QueueSearchBox=New-TextBox 75 28 420;$queueListGroup.Controls.Add($script:QueueSearchBox)
$script:QueueList=New-Object Windows.Forms.CheckedListBox
$script:QueueList.Location=[Drawing.Point]::new(18,65);$script:QueueList.Size=[Drawing.Size]::new(1060,445)
$script:QueueList.CheckOnClick=$true;$script:QueueList.Font=[Drawing.Font]::new("Segoe UI",9)
$script:QueueList.HorizontalScrollbar=$true;$queueListGroup.Controls.Add($script:QueueList)
$script:SelectAllQueuesButton=New-Button "Select All" 18 525 120;$queueListGroup.Controls.Add($script:SelectAllQueuesButton)
$script:ClearQueueSelectionButton=New-Button "Clear Selection" 150 525 140 32 ([Drawing.Color]::FromArgb(105,115,125));$queueListGroup.Controls.Add($script:ClearQueueSelectionButton)

# Status bar
$statusPanel=New-Object Windows.Forms.Panel
$statusPanel.Dock=[Windows.Forms.DockStyle]::Fill;$statusPanel.BackColor=[Drawing.Color]::White;$root.Controls.Add($statusPanel,0,3)
$script:StatusLabel=New-Object Windows.Forms.ToolStripStatusLabel;$script:StatusLabel.Text="Ready"
$statusStrip=New-Object Windows.Forms.StatusStrip;$statusStrip.Dock=[Windows.Forms.DockStyle]::Fill
[void]$statusStrip.Items.Add($script:StatusLabel);$statusPanel.Controls.Add($statusStrip)

# =====================================================================
# Responsive scanner layout: stretch sections and grid with the tab page.
$scannerInfo.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
$scannerRefGroup.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
$scanOptions.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
$resultsGroup.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Bottom -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
$script:ScanGrid.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Bottom -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
foreach($control in @($script:ScanTotalLabel,$script:ScanAssignedLabel,$script:ScanAvailableLabel,$script:ScanOtherLabel,$script:ScanProgressLabel)){
    $control.Anchor=[Windows.Forms.AnchorStyles]::Bottom -bor [Windows.Forms.AnchorStyles]::Left
}
foreach($control in @($script:RecheckScanButton,$script:ExportScanButton,$script:ClearScanButton)){
    $control.Anchor=[Windows.Forms.AnchorStyles]::Bottom -bor [Windows.Forms.AnchorStyles]::Right
}
$script:ScanProgress.Anchor=[Windows.Forms.AnchorStyles]::Bottom -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
$script:ShowAllNumbersCheck.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Right
$script:ExportScanButton.Left=$resultsGroup.ClientSize.Width-260
$script:ClearScanButton.Left=$resultsGroup.ClientSize.Width-135
$script:RecheckScanButton.Left=$resultsGroup.ClientSize.Width-400
$script:ScanProgress.Width=$resultsGroup.ClientSize.Width-45
$script:ScanGrid.Width=$resultsGroup.ClientSize.Width-30
$script:ScanGrid.Height=$resultsGroup.ClientSize.Height-135
$script:ScanProgress.Top=$resultsGroup.ClientSize.Height-60
$script:ScanProgressLabel.Top=$resultsGroup.ClientSize.Height-35

# =====================================================================
# FULL RESPONSIVE DASHBOARD LAYOUT
# Reflows the existing controls; no workflow or action is removed.
$form.WindowState=[Windows.Forms.FormWindowState]::Maximized
$form.MinimumSize=[Drawing.Size]::new(1100,700)
$provisionTab.AutoScroll=$false;$scannerTab.AutoScroll=$false;$queueTab.AutoScroll=$false

# Compact application chrome: title bar, connection toolbar, workspace and status.
$root.RowStyles[0].Height=68
$root.RowStyles[1].Height=66
$root.RowStyles[3].Height=25
$header.Padding=[Windows.Forms.Padding]::new(20,4,18,4)
$ht.Location=[Drawing.Point]::new(22,7);$ht.Size=[Drawing.Size]::new(700,34)
$ht.Font=[Drawing.Font]::new("Segoe UI Semibold",17,[Drawing.FontStyle]::Bold)
$hs.Location=[Drawing.Point]::new(24,41);$hs.Size=[Drawing.Size]::new(800,18)
$themeLabel.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Right
$themePicker.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Right
$themeLabel.Location=[Drawing.Point]::new([Math]::Max(650,$header.ClientSize.Width-275),14)
$themePicker.Location=[Drawing.Point]::new([Math]::Max(710,$header.ClientSize.Width-215),10)
$cp.Padding=[Windows.Forms.Padding]::new(18,5,18,4)
$script:AdminUpnBox.Location=[Drawing.Point]::new(105,5);$script:AdminUpnBox.Width=250
$script:DeviceAuthCheck.Location=[Drawing.Point]::new(375,8)
$script:ConnectButton.Location=[Drawing.Point]::new(565,4);$script:ConnectButton.Size=[Drawing.Size]::new(112,34)
$script:ConnectionStatus.Location=[Drawing.Point]::new(695,8)
$script:ConnectionInfo.Location=[Drawing.Point]::new(18,39);$script:ConnectionInfo.Size=[Drawing.Size]::new(900,18)
foreach($control in @($script:AdminUpnBox,$script:DeviceAuthCheck,$script:ConnectButton,$script:ConnectionStatus,$script:ConnectionInfo)){
    $control.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Left
}
$tabs.Padding=[Drawing.Point]::new(14,7)
$tabs.Font=[Drawing.Font]::new("Segoe UI Semibold",9,[Drawing.FontStyle]::Bold)
$tabs.SizeMode=[Windows.Forms.TabSizeMode]::Normal

# Consistent typography and comfortable touch targets for every action.
foreach($control in @($script:ConnectButton,$script:FetchReferenceButton,$script:FetchTargetButton,$script:RefreshTargetConfigButton,
    $script:ApplyPoliciesButton,$script:ApplyAllButton,$script:AssignNumberButton,$script:OpenScannerButton,
    $script:FetchScannerReferenceButton,$script:ScanButton,$script:ScanCustomButton,$script:TenantInventoryButton,
    $script:CancelScanButton,$script:RecheckScanButton,$script:ExportScanButton,$script:ClearScanButton,
    $script:LoadQueuesButton,$script:AddToQueuesButton,$script:SelectAllQueuesButton,$script:ClearQueueSelectionButton)){
    $control.FlatStyle=[Windows.Forms.FlatStyle]::Flat
    $control.FlatAppearance.BorderSize=0
    $control.Font=[Drawing.Font]::new("Segoe UI Semibold",9,[Drawing.FontStyle]::Bold)
    $control.Cursor=[Windows.Forms.Cursors]::Hand
    $control.Height=[Math]::Max(32,$control.Height)
}
foreach($grid in @($script:ScanGrid)){
    $grid.BorderStyle=[Windows.Forms.BorderStyle]::None
    $grid.CellBorderStyle=[Windows.Forms.DataGridViewCellBorderStyle]::SingleHorizontal
    $grid.ColumnHeadersHeight=36
    $grid.ColumnHeadersHeightSizeMode=[Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $grid.RowTemplate.Height=30
    $grid.DefaultCellStyle.Padding=[Windows.Forms.Padding]::new(6,2,6,2)
    $grid.ColumnHeadersDefaultCellStyle.Padding=[Windows.Forms.Padding]::new(6,3,6,3)
    $grid.ColumnHeadersDefaultCellStyle.Alignment=[Windows.Forms.DataGridViewContentAlignment]::MiddleLeft
    $grid.DefaultCellStyle.SelectionBackColor=$script:C.Accent
    $grid.AlternatingRowsDefaultCellStyle.BackColor=$script:C.Surface
}
$script:ScanGrid.Columns["Number"].FillWeight=24
$script:ScanGrid.Columns["State"].FillWeight=14
$script:ScanGrid.Columns["Owner"].FillWeight=34
$script:ScanGrid.Columns["Details"].FillWeight=28
$script:ScanGrid.Columns["Number"].MinimumWidth=145
$script:ScanGrid.Columns["State"].MinimumWidth=100
$script:ScanGrid.Columns["Owner"].MinimumWidth=210
$script:ScanGrid.Columns["Details"].MinimumWidth=190
$script:QueueList.BorderStyle=[Windows.Forms.BorderStyle]::FixedSingle
$script:QueueList.IntegralHeight=$false
$script:QueueSearchBox.PlaceholderText="Search queues by name..."
$script:TargetConfigBox.WordWrap=$false
$script:LogBox.WordWrap=$false

# All tab layouts are calculated independently from the actual client area.
# This prevents the old fixed-coordinate layout from clipping at different DPI
# settings or when the window is resized.
function Update-VoiceDashboardLayout {
    if(-not $form -or $form.IsDisposed){return}
    $pw=$provisionTab.ClientSize.Width;$ph=$provisionTab.ClientSize.Height
    if($pw -gt 100 -and $ph -gt 100){
        $gw=[Math]::Max(600,$pw-32)
        $x=16;$y=10
        $refGroup.SetBounds($x,$y,$gw,78);$y+=88
        $targetGroup.SetBounds($x,$y,$gw,136);$y+=146
        $policyGroup.SetBounds($x,$y,$gw,220);$y+=230
        $phoneGroup.SetBounds($x,$y,$gw,92);$y+=102
        $logGroup.SetBounds($x,$y,$gw,[Math]::Max(92,$ph-$y-10))
        $script:ReferenceUserBox.SetBounds(130,29,[Math]::Min(430,$gw-590),27)
        $script:FetchReferenceButton.SetBounds([Math]::Min($gw-175,580),27,150,34)
        $script:ReferenceInfoLabel.SetBounds(18,61,$gw-36,20)
        $script:TargetUserBox.SetBounds(130,29,[Math]::Min(430,$gw-590),27)
        $script:FetchTargetButton.SetBounds([Math]::Min($gw-500,580),27,135,34)
        $script:RefreshTargetConfigButton.SetBounds([Math]::Min($gw-300,725),27,190,34)
        $script:TargetInfoLabel.SetBounds(18,65,$gw-36,20)
        $script:TargetConfigBox.SetBounds(18,91,$gw-36,34)
        $script:TargetConfigBox.ScrollBars=[Windows.Forms.ScrollBars]::Horizontal
        $half=[Math]::Floor(($gw-70)/2)
        for($i=0;$i -lt $script:PolicyDefinitions.Count;$i++){
            $d=$script:PolicyDefinitions[$i]
            $col=if($i -lt 3){0}else{1};$r=if($col -eq 0){$i}else{$i-3}
            $base=if($col -eq 0){20}else{[int]($gw/2)+10}
            $label=$policyGroup.Controls | Where-Object { $_ -is [Windows.Forms.Label] -and $_.Text -eq $d.Label } | Select-Object -First 1
            if($label){$label.SetBounds($base,29+($r*39),205,24)}
            $combo=$script:PolicyControls[$d.Key]
            $combo.SetBounds($base+210,26+($r*39),[Math]::Max(170,$half-245),27)
        }
        $script:EnterpriseVoiceCheck.SetBounds(20,151,[Math]::Min(440,$half),24)
        $script:ApplyPoliciesButton.SetBounds(20,180,190,34)
        $script:ApplyAllButton.SetBounds(220,180,190,34)
        $script:IncludePhoneCheck.SetBounds(430,185,190,24)
        $script:IncludeQueuesCheck.SetBounds(635,185,250,24)
        $script:PhoneNumberBox.SetBounds(125,29, [Math]::Min(270,$gw-850),27)
        $script:NumberTypeCombo.SetBounds(495,29,165,27)
        $script:AssignNumberButton.SetBounds(680,27,145,35)
        $script:OpenScannerButton.SetBounds(840,27,190,35)
        $script:ReferencePhoneLabel.SetBounds(18,65,$gw-36,20)
        $script:LogBox.SetBounds(12,22,$gw-24,[Math]::Max(60,$logGroup.ClientSize.Height-32))
    }

    $sw=$scannerTab.ClientSize.Width;$sh=$scannerTab.ClientSize.Height
    if($sw -gt 100 -and $sh -gt 100){
        $gw=[Math]::Max(600,$sw-32)
        $scannerInfo.SetBounds(16,7,$gw-20,24)
        $scannerRefGroup.SetBounds(16,35,$gw,88)
        $scanOptions.SetBounds(16,131,$gw,125)
        $resultsGroup.SetBounds(16,264,$gw,[Math]::Max(260,$sh-276))
        $script:ScannerReferenceBox.SetBounds(130,27,[Math]::Min(370,$gw-760),27)
        $script:FetchScannerReferenceButton.SetBounds([Math]::Min(515,$gw-230),25,205,34)
        $script:ScannerReferencePhone.SetBounds(18,65,[Math]::Min(620,$gw-450),20)
        $script:ScannerCountryPrefixLabel.SetBounds([Math]::Min(660,$gw-420),65,400,20)
        $script:ScanBaseBox.SetBounds(125,39,240,27)
        $script:ScanStartBox.SetBounds(425,39,90,27);$script:ScanEndBox.SetBounds(570,39,90,27)
        $script:ScanButton.SetBounds(680,37,130,34);$script:ScanCustomButton.SetBounds(820,37,130,34)
        $script:CountryCodeBox.SetBounds(340,89,150,27)
        $script:TenantInventoryButton.SetBounds(510,87,205,34)
        $script:CancelScanButton.SetBounds(730,87,95,34)
        $script:ShowAllNumbersCheck.SetBounds([Math]::Max(845,$gw-250),92,240,25)
        $rh=$resultsGroup.ClientSize.Height
        $gridH=[Math]::Max(130,$rh-130)
        $script:ScanGrid.SetBounds(12,25,$gw-24,$gridH)
        $statsY=$rh-94
        $script:ScanTotalLabel.SetBounds(15,$statsY,120,24)
        $script:ScanAssignedLabel.SetBounds(145,$statsY,140,24)
        $script:ScanAvailableLabel.SetBounds(295,$statsY,150,24)
        $script:ScanOtherLabel.SetBounds(455,$statsY,220,24)
        $script:RecheckScanButton.SetBounds([Math]::Max(680,$gw-450),$statsY-5,130,32)
        $script:ExportScanButton.SetBounds([Math]::Max(820,$gw-310),$statsY-5,115,32)
        $script:ClearScanButton.SetBounds([Math]::Max(945,$gw-175),$statsY-5,125,32)
        $script:ScanProgress.SetBounds(15,$rh-58,$gw-45,16)
        $script:ScanProgressLabel.SetBounds(15,$rh-36,$gw-45,20)
    }

    $qw=$queueTab.ClientSize.Width;$qh=$queueTab.ClientSize.Height
    if($qw -gt 100 -and $qh -gt 100){
        $gw=[Math]::Max(600,$qw-32)
        $queueTop.SetBounds(16,10,$gw,95)
        $queueListGroup.SetBounds(16,115,$gw,[Math]::Max(220,$qh-127))
        $script:QueueTargetBox.SetBounds(120,29,[Math]::Min(350,$gw-700),27)
        $script:LoadQueuesButton.SetBounds(490,27,150,34)
        $script:AddToQueuesButton.SetBounds(655,27,240,34)
        $script:QueueCountLabel.SetBounds(18,70,$gw-36,20)
        $script:QueueSearchBox.SetBounds(75,28,[Math]::Max(220,$gw-120),27)
        $listH=$queueListGroup.ClientSize.Height
        $script:QueueList.SetBounds(18,65,$gw-36,[Math]::Max(100,$listH-125))
        $script:SelectAllQueuesButton.SetBounds(18,$listH-48,120,32)
        $script:ClearQueueSelectionButton.SetBounds(150,$listH-48,140,32)
    }
}
$tabs.Add_SelectedIndexChanged({Update-VoiceDashboardLayout})
$form.Add_Resize({Update-VoiceDashboardLayout})
$form.Add_Shown({Update-VoiceDashboardLayout})

# EVENT HANDLERS
# =====================================================================

# Live theme changes (no restart required)
$themePicker.Add_SelectedIndexChanged({
    if($themePicker.SelectedItem){$script:ActiveTheme=[string]$themePicker.SelectedItem;Set-TeamsTheme -Name $script:ActiveTheme}
})

# Connect
 $script:ConnectButton.Add_Click({
    $account=$script:AdminUpnBox.Text.Trim()
    if(-not $account){Show-Message "Enter the admin UPN first." "Missing UPN" "Warning";return}
    if(-not (Test-TeamsModule)){Show-Message "MicrosoftTeams module is not installed.`n`nInstall-Module MicrosoftTeams -Scope CurrentUser" "Module Missing" "Error";return}
    if(Test-ExistingTeamsConnection){Update-ConnectionUI $true;Load-PolicyLists;Show-Message "An existing Teams connection was detected. No new sign-in was required.";return}
    try {
        $script:ConnectButton.Enabled=$false;Set-Status "Connecting to Microsoft Teams..."
        if($script:DeviceAuthCheck.Checked){Connect-MicrosoftTeams -AccountId $account -UseDeviceAuthentication -ErrorAction Stop | Out-Null}
        else{Connect-MicrosoftTeams -AccountId $account -ErrorAction Stop | Out-Null}
        if(-not (Test-ExistingTeamsConnection)){throw "Teams sign-in could not be verified with Get-CsTenant."}
        Update-ConnectionUI $true;Load-PolicyLists;Set-Status "Connected.";Write-Log "Connected to Microsoft Teams."
        Show-Message "Connected to Microsoft Teams successfully."
    } catch {Update-ConnectionUI $false;Write-Log "Connection failed: $_" "ERROR";Show-Message "Connection failed:`n$_" "Connection Error" "Error"}
    finally {$script:ConnectButton.Enabled=$true}
})

# Fetch reference
$script:FetchReferenceButton.Add_Click({
    if(-not (Require-TeamsConnection)){return}
    $identity=$script:ReferenceUserBox.Text.Trim()
    if(-not $identity){Show-Message "Enter the reference user's UPN." "Reference User Required" "Warning";return}
    Set-Status "Fetching reference user...";$user=Get-UserInfo $identity
    if(-not $user){$script:ReferenceInfoLabel.Text="Reference user not found.";$script:ReferenceInfoLabel.ForeColor=$script:C.Red;return}
    $script:ReferenceUser=$user;Load-ReferencePolicies $user
    $phone=Normalize-PhoneNumber $user.LineURI
    $script:ReferenceInfoLabel.Text="$($user.DisplayName)  |  $($user.UserPrincipalName)  |  Enterprise Voice: $($user.EnterpriseVoiceEnabled)"
    $script:ReferenceInfoLabel.ForeColor=$script:C.Green;$script:ScannerReferenceBox.Text=$user.UserPrincipalName
    Write-Log "Reference user loaded: $($user.UserPrincipalName)"
    if($phone){Write-Log "Reference phone number: $phone"}else{Write-Log "Reference user has no LineURI." "WARN"}
    Set-Status "Reference user loaded."
})

# Fetch target + current settings
$script:FetchTargetButton.Add_Click({
    if(-not (Require-TeamsConnection)){return}
    $identity=$script:TargetUserBox.Text.Trim()
    if(-not $identity){Show-Message "Enter the target user's UPN." "Target User Required" "Warning";return}
    Set-Status "Fetching target user...";$user=Get-UserInfo $identity
    if(-not $user){$script:TargetInfoLabel.Text="Target user not found.";$script:TargetInfoLabel.ForeColor=$script:C.Red;return}
    $script:TargetUser=$user;$script:QueueTargetBox.Text=$user.UserPrincipalName
    $script:TargetInfoLabel.Text="$($user.DisplayName)  |  $($user.UserPrincipalName)  |  Enterprise Voice: $($user.EnterpriseVoiceEnabled)"
    $script:TargetInfoLabel.ForeColor=$script:C.Green
    Show-TargetConfiguration $user
    Write-Log "Target user loaded: $($user.UserPrincipalName)";Set-Status "Target user loaded."
})
$script:RefreshTargetConfigButton.Add_Click({Refresh-TargetConfiguration})

# Apply policies only
$script:ApplyPoliciesButton.Add_Click({
    if(-not (Require-TeamsConnection)){return}
    $identity=Get-TargetIdentity
    if(-not $identity){Show-Message "Fetch a valid target user first." "Target Required" "Warning";return}
    if(-not (Confirm-Action "Apply the displayed voice policies to:`n`n$identity`n`nContinue?" "Confirm Policy Changes")){return}
    $result=Apply-UserPolicies -Identity $identity
    Set-Status "Voice policy operation completed."
    Show-Message "Voice policy operation completed.`nSucceeded: $($result.Success)`nFailed: $($result.Failed)`n`nReview the Activity Log." "Policy Results"
    Refresh-TargetConfiguration
})
$script:ApplyAllButton.Add_Click({Apply-AllSettings})

# Phone number buttons
$script:AssignNumberButton.Add_Click({
    $ok=Assign-PhoneNumber
    if($ok){Set-Status "Phone number assignment command completed.";Show-Message "Phone number assignment command completed successfully.";Refresh-TargetConfiguration}
})
$script:OpenScannerButton.Add_Click({
    $tabs.SelectedTab=$scannerTab
    if($script:ReferenceUser){$script:ScannerReferenceBox.Text=$script:ReferenceUser.UserPrincipalName}
})

# Scanner reference
$script:FetchScannerReferenceButton.Add_Click({
    if(-not (Require-TeamsConnection)){return}
    $identity=$script:ScannerReferenceBox.Text.Trim()
    if(-not $identity){Show-Message "Enter the reference user's UPN." "Reference User Required" "Warning";return}
    $user=Get-UserInfo $identity
    if(-not $user){Show-Message "Could not find the reference user." "User Not Found" "Error";return}
    $script:ReferenceUser=$user;$script:ReferenceUserBox.Text=$user.UserPrincipalName
    $script:ScannerReferenceBox.Text=$user.UserPrincipalName
    $number=Normalize-PhoneNumber $user.LineURI
    if(-not $number){$script:ScannerReferencePhone.Text="Phone number: none assigned";$script:ScannerCountryPrefixLabel.Text="Detected calling code: —";Show-Message "This reference user has no Teams phone number. You can still enter a country code and search the tenant inventory." "No Phone Number" "Warning";return}
    $countryCode=Get-CountryCallingCode $number
    $base=Get-NumberBase $number
    $script:ScannerReferencePhone.Text="Phone number: $number"
    if($countryCode){
        $script:CountryCodeBox.Text=$countryCode
        $script:ScannerCountryPrefixLabel.Text="Detected calling code: $countryCode"
        Write-Log "Detected country calling code $countryCode from reference user's number."
    } else {
        $script:ScannerCountryPrefixLabel.Text="Detected calling code: not recognized"
        Write-Log "Could not automatically identify the calling code for $number. Enter it manually." "WARN"
    }
    if($base){$script:ScanBaseBox.Text=$base;$script:ScanStartBox.Text="00";$script:ScanEndBox.Text="99"}
    Write-Log "Reference user loaded: $($user.DisplayName) <$($user.UserPrincipalName)>; phone: $number"
    Set-Status "Reference user and phone details loaded."
})

# Scanner actions
$script:ScanButton.Add_Click({
    $base=Normalize-PhoneNumber $script:ScanBaseBox.Text
    $startText=$script:ScanStartBox.Text.Trim(); $endText=$script:ScanEndBox.Text.Trim()
    [long]$start=0; [long]$end=0
    if(-not $base){Show-Message "Enter a prefix or fetch a reference user first." "Prefix Required" "Warning";return}
    if($startText -notmatch "^\d+$" -or $endText -notmatch "^\d+$" -or -not [long]::TryParse($startText,[ref]$start) -or -not [long]::TryParse($endText,[ref]$end)){Show-Message "Start and end suffixes must contain digits only." "Invalid Range" "Warning";return}
    Scan-PhoneNumberRange -BaseNumber $base -StartSuffix $start -EndSuffix $end
})
$script:ScanCustomButton.Add_Click({
    $script:ScanStartBox.Text="00";$script:ScanEndBox.Text="99"
    $script:ScanStartBox.Focus()
    Set-Status "Range suffixes reset to 00–99."
})
$script:CancelScanButton.Add_Click({$script:ScanCancelled=$true;Set-Status "Cancelling scan..."})
$script:ShowAllNumbersCheck.Add_CheckedChanged({Refresh-ScanGrid})
$script:TenantInventoryButton.Add_Click({Start-TenantNumberInventory})
$script:RecheckScanButton.Add_Click({Recheck-UnverifiedNumbers})
$script:ExportScanButton.Add_Click({Export-ScanResults})
$script:ClearScanButton.Add_Click({
    $script:ScanResults.Clear();$script:ScanGrid.Rows.Clear();Update-ScanSummary
    $script:ScanProgressLabel.Text="Results cleared.";Set-Status "Scan results cleared.";Write-Log "Phone number scan results cleared."
})
$script:ScanGrid.Add_KeyDown({
    if($_.Control -and $_.KeyCode -eq [Windows.Forms.Keys]::C -and $script:ScanGrid.GetCellCount([Windows.Forms.DataGridViewElementStates]::Selected) -gt 0){
        try {
            $data=$script:ScanGrid.GetClipboardContent()
            if($data){[Windows.Forms.Clipboard]::SetDataObject($data,$true);Set-Status "Copied selected scan result cells to clipboard."}
        } catch {Set-Status "Clipboard error: $($_.Exception.Message)"}
    }
})
$script:QueueList.Add_KeyDown({
    if($_.Control -and $_.KeyCode -eq [Windows.Forms.Keys]::C -and $script:QueueList.SelectedItems.Count -gt 0){
        try {[Windows.Forms.Clipboard]::SetText((@($script:QueueList.SelectedItems | ForEach-Object {[string]$_}) -join "`r`n"));Set-Status "Copied selected Call Queue entries."}
        catch {Set-Status "Clipboard error: $($_.Exception.Message)"}
    }
})
$script:ScanGrid.Add_CellDoubleClick({
    param($sender,$eventArgs)
    if($eventArgs.RowIndex -lt 0){return}
    $row=$script:ScanGrid.Rows[$eventArgs.RowIndex]
    $number=[string]$row.Cells["Number"].Value
    $state=[string]$row.Cells["State"].Value

    if($state -eq "Assigned"){
        Show-Message "This number is already assigned and cannot be selected." "Number Already Assigned" "Warning"
        return
    }

    # Unverified rows may be selected, but the assignment workflow performs
    # a fresh Teams check and will still block the operation unless Unassigned
    # and a supported number type are explicitly returned.
    $script:PhoneNumberBox.Text=$number
    $tabs.SelectedTab=$provisionTab

    if($state -eq "Available"){
        Write-Log "Selected available number $number for assignment."
        Set-Status "Selected $number (Available)."
    } else {
        Write-Log "Selected $number for a fresh availability check (scanner status: $state)." "WARN"
        Set-Status "Selected $number - availability will be rechecked before assignment."
        Show-Message "Teams did not return a clear assignment record during the scan. The number has been selected, but it is not marked as available. When you assign it, the script will check Teams again and will stop if availability cannot be confirmed." "Number Selected - Verification Required" "Information"
    }
})

# Call Queue standalone controls
$script:LoadQueuesButton.Add_Click({Load-CallQueues})
$script:QueueList.Add_ItemCheck({
    param($sender,$eventArgs)
    if($script:QueueUpdating){return}
    $item=$script:QueueList.Items[$eventArgs.Index];$id=[string]$item.Identity
    if($eventArgs.NewValue -eq [Windows.Forms.CheckState]::Checked){[void]$script:SelectedQueueIds.Add($id)}
    else{[void]$script:SelectedQueueIds.Remove($id)}
})
$script:QueueSearchBox.Add_TextChanged({Refresh-QueueList})
$script:SelectAllQueuesButton.Add_Click({
    foreach($item in $script:QueueList.Items){[void]$script:SelectedQueueIds.Add([string]$item.Identity)}
    Refresh-QueueList
})
$script:ClearQueueSelectionButton.Add_Click({$script:SelectedQueueIds.Clear();Refresh-QueueList})
$script:AddToQueuesButton.Add_Click({
    if($script:TargetUserBox.Text.Trim()) {
        $script:QueueTargetBox.Text=$script:TargetUserBox.Text.Trim()
    }
    $result=Add-TargetToSelectedQueues
    if($result){Set-Status "Standalone Call Queue operation completed.";Show-Message "Call Queue operation completed.`nAdded: $($result.Success)`nAlready members: $($result.Skipped)`nFailed: $($result.Failed)" "Call Queue Results"}
})

# ---------------------------------------------------------------------
# STARTUP
# ---------------------------------------------------------------------
Write-Log "DFDS Teams Voice Provisioning started."
Set-TeamsTheme -Name $script:ActiveTheme
Write-Log "Checking for an existing Microsoft Teams session..."
if(Test-TeamsModule) {
    if(Test-ExistingTeamsConnection){Update-ConnectionUI $true;Load-PolicyLists;Write-Log "Existing Teams connection detected."}
    else{Update-ConnectionUI $false;Write-Log "No existing Teams connection detected. Use Connect to sign in."}
} else {Update-ConnectionUI $false;Write-Log "MicrosoftTeams module is not installed." "WARN"}
$form.Add_Shown({$form.Activate()})
[void]$form.ShowDialog()
