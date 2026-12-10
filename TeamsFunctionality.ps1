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
        if($control -is [Windows.Forms.TabPage]){
            $control.BackColor=$p.Form
        }
        elseif($control -is [Windows.Forms.Panel]){
            if($control -eq $header -or $control.Tag -eq "DashboardCard"){$control.BackColor=$p.Panel}
            elseif($control -eq $cp -or $control -eq $statusPanel){$control.BackColor=$p.Surface}
            else{$control.BackColor=$p.Form}
        }
        elseif($control -is [Windows.Forms.GroupBox]){
            $control.BackColor=$p.Form
            $control.ForeColor=$p.Accent
        }
        elseif($control -is [Windows.Forms.TextBox] -or $control -is [Windows.Forms.ComboBox] -or $control -is [Windows.Forms.ListBox] -or $control -is [Windows.Forms.CheckedListBox]){
            $control.BackColor=$p.Input; $control.ForeColor=$p.Text
            if($control -is [Windows.Forms.ComboBox]){$control.FlatStyle=[Windows.Forms.FlatStyle]::Flat}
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
            if($control.Tag -eq "SectionTitle"){$control.ForeColor=$p.Accent}
            elseif($control -eq $script:ConnectionStatus){$control.ForeColor=if($script:Connected){$p.Accent2}else{$p.Danger}}
            elseif($control -eq $script:ConnectionInfo){$control.ForeColor=$p.Muted}
            else{
                $control.ForeColor=$p.Text
                if($control.Text -match 'No .*loaded|not loaded|Checking|Ready|Range is derived'){$control.ForeColor=$p.Muted}
            }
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
    if($tabs -and -not $tabs.IsDisposed){$tabs.Invalidate()}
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
    $c.Font=if($Bold){[Drawing.Font]::new("Segoe UI",9.5,[Drawing.FontStyle]::Bold)}else{[Drawing.Font]::new("Segoe UI",9.5)}
    return $c
}
function New-TextBox {
    param([int]$X,[int]$Y,[int]$Width,[string]$Text="",[bool]$ReadOnly=$false)
    $c=New-Object Windows.Forms.TextBox
    $c.Location=[Drawing.Point]::new($X,$Y); $c.Size=[Drawing.Size]::new($Width,27)
    $c.Text=$Text; $c.ReadOnly=$ReadOnly; $c.Font=[Drawing.Font]::new("Segoe UI",9.5)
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
    $b.ForeColor=[Drawing.Color]::White; $b.Font=[Drawing.Font]::new("Segoe UI Semibold",9.5,[Drawing.FontStyle]::Bold)
    $b.Cursor=[Windows.Forms.Cursors]::Hand
    return $b
}
function New-Combo {
    param([int]$X,[int]$Y,[int]$Width)
    $c=New-Object Windows.Forms.ComboBox
    $c.Location=[Drawing.Point]::new($X,$Y); $c.Size=[Drawing.Size]::new($Width,27)
    $c.DropDownStyle=[Windows.Forms.ComboBoxStyle]::DropDown
    $c.FlatStyle=[Windows.Forms.FlatStyle]::Flat
    $c.Font=[Drawing.Font]::new("Segoe UI",9.5)
    $c.BackColor=$script:C.Input
    $c.ForeColor=$script:C.Text
    $c.IntegralHeight=$false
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
# MODERN DASHBOARD UI
# The original Teams provisioning, phone scanning, assignment and queue
# functions above are intentionally kept separate from this presentation.
# =====================================================================

function New-DashboardCard {
    param([string]$Title)
    $card=New-Object Windows.Forms.Panel
    $card.Dock=[Windows.Forms.DockStyle]::Fill
    $card.Margin=[Windows.Forms.Padding]::new(6)
    $card.BorderStyle=[Windows.Forms.BorderStyle]::FixedSingle
    $card.Tag="DashboardCard"
    $titleLabel=New-Label $Title 14 8 600 24 $true
    $titleLabel.Tag="SectionTitle"
    $titleLabel.Font=[Drawing.Font]::new("Segoe UI Semibold",9,[Drawing.FontStyle]::Bold)
    $card.Controls.Add($titleLabel)
    return $card
}

function New-DashboardLayout {
    param([int]$Rows)
    $layout=New-Object Windows.Forms.TableLayoutPanel
    $layout.Dock=[Windows.Forms.DockStyle]::Fill
    $layout.Margin=[Windows.Forms.Padding]::Empty
    $layout.Padding=[Windows.Forms.Padding]::new(8)
    $layout.ColumnCount=1
    $layout.ColumnStyles.Clear()
    [void]$layout.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new([Windows.Forms.SizeType]::Percent,100))
    $layout.RowCount=$Rows
    $layout.GrowStyle=[Windows.Forms.TableLayoutPanelGrowStyle]::FixedSize
    return $layout
}

$form=New-Object Windows.Forms.Form
$form.Text="DFDS | Teams Voice Operations"
$form.Size=[Drawing.Size]::new(1440,900)
$form.MinimumSize=[Drawing.Size]::new(1100,700)
$form.StartPosition=[Windows.Forms.FormStartPosition]::CenterScreen
$form.BackColor=$script:C.Background
$form.ForeColor=$script:C.Text
$form.Font=[Drawing.Font]::new("Segoe UI",9)
$form.AutoScaleMode=[Windows.Forms.AutoScaleMode]::Dpi
$form.WindowState=[Windows.Forms.FormWindowState]::Maximized
$form.KeyPreview=$true

# Main application frame: brand header, connection toolbar, workspace and status.
$root=New-Object Windows.Forms.TableLayoutPanel
$root.Dock=[Windows.Forms.DockStyle]::Fill
$root.Margin=[Windows.Forms.Padding]::Empty
$root.Padding=[Windows.Forms.Padding]::Empty
$root.ColumnCount=1
$root.RowCount=4
[void]$root.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new([Windows.Forms.SizeType]::Percent,100))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,68))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,72))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Percent,100))
[void]$root.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,28))
$form.Controls.Add($root)

# Brand header and live theme selector.
$header=New-Object Windows.Forms.Panel
$header.Dock=[Windows.Forms.DockStyle]::Fill
$header.BackColor=$script:C.Navy
$root.Controls.Add($header,0,0)

$brand=New-Label "DFDS" 20 10 76 34 $true
$brand.Font=[Drawing.Font]::new("Segoe UI Semibold",18,[Drawing.FontStyle]::Bold)
$brand.ForeColor=[Drawing.Color]::White
$header.Controls.Add($brand)

$ht=New-Label "Teams Voice Operations" 103 9 650 30 $true
$ht.Font=[Drawing.Font]::new("Segoe UI Semibold",16,[Drawing.FontStyle]::Bold)
$ht.ForeColor=[Drawing.Color]::White
$header.Controls.Add($ht)

$hs=New-Label "Provision users  |  Manage numbers  |  Administer call queues" 105 39 700 18
$hs.ForeColor=[Drawing.Color]::FromArgb(220,232,244)
$header.Controls.Add($hs)

$themeLabel=New-Label "APPEARANCE" 0 17 88 20 $true
$themeLabel.ForeColor=[Drawing.Color]::White
$themeLabel.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Right
$header.Controls.Add($themeLabel)

$themePicker=New-Object Windows.Forms.ComboBox
$themePicker.DropDownStyle=[Windows.Forms.ComboBoxStyle]::DropDownList
$themePicker.Font=[Drawing.Font]::new("Segoe UI",9)
$themePicker.Size=[Drawing.Size]::new(190,28)
$themePicker.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Right
foreach($themeName in ($script:ThemePalettes.Keys | Sort-Object)){[void]$themePicker.Items.Add($themeName)}
$themePicker.SelectedItem=$script:ActiveTheme
$header.Controls.Add($themePicker)

# Persistent Microsoft Teams connection toolbar.
$cp=New-Object Windows.Forms.Panel
$cp.Dock=[Windows.Forms.DockStyle]::Fill
$cp.BackColor=$script:C.Surface
$cp.Padding=[Windows.Forms.Padding]::new(18,5,18,4)
$root.Controls.Add($cp,0,1)

$cp.Controls.Add((New-Label "ADMIN UPN" 18 11 82 22 $true))
$script:AdminUpnBox=New-TextBox 105 7 250 "azadm@dfds.com"
$cp.Controls.Add($script:AdminUpnBox)

$script:DeviceAuthCheck=New-Object Windows.Forms.CheckBox
$script:DeviceAuthCheck.Text="Use device authentication"
$script:DeviceAuthCheck.Location=[Drawing.Point]::new(372,10)
$script:DeviceAuthCheck.Size=[Drawing.Size]::new(190,24)
$script:DeviceAuthCheck.Checked=$true
$cp.Controls.Add($script:DeviceAuthCheck)

$script:ConnectButton=New-Button "Connect to Teams" 565 5 150 36
$cp.Controls.Add($script:ConnectButton)

$script:ConnectionStatus=New-Label "● Not connected" 735 10 170 24 $true
$script:ConnectionStatus.ForeColor=$script:C.Red
$cp.Controls.Add($script:ConnectionStatus)

$script:ConnectionInfo=New-Label "Checking for an existing Microsoft Teams session..." 18 43 1000 18
$script:ConnectionInfo.ForeColor=$script:C.Muted
$cp.Controls.Add($script:ConnectionInfo)

# Workspace navigation.
$tabs=New-Object Windows.Forms.TabControl
$tabs.Dock=[Windows.Forms.DockStyle]::Fill
$tabs.Font=[Drawing.Font]::new("Segoe UI Semibold",9,[Drawing.FontStyle]::Bold)
$tabs.Padding=[Drawing.Point]::new(18,8)
$tabs.SizeMode=[Windows.Forms.TabSizeMode]::Fixed
$tabs.DrawMode=[Windows.Forms.TabDrawMode]::OwnerDrawFixed
$tabs.ItemSize=[Drawing.Size]::new(190,34)
$root.Controls.Add($tabs,0,2)

$provisionTab=New-Object Windows.Forms.TabPage
$provisionTab.Text="  User Provisioning  "
$provisionTab.BackColor=$script:C.Background
$provisionTab.Padding=[Windows.Forms.Padding]::Empty
[void]$tabs.TabPages.Add($provisionTab)

$scannerTab=New-Object Windows.Forms.TabPage
$scannerTab.Text="  Number Explorer  "
$scannerTab.BackColor=$script:C.Background
$scannerTab.Padding=[Windows.Forms.Padding]::Empty
[void]$tabs.TabPages.Add($scannerTab)

$queueTab=New-Object Windows.Forms.TabPage
$queueTab.Text="  Call Queue Management  "
$queueTab.BackColor=$script:C.Background
$queueTab.Padding=[Windows.Forms.Padding]::Empty
[void]$tabs.TabPages.Add($queueTab)

# Draw tabs using the active palette so native white tab headers do not
# clash with the dark dashboard.
$tabs.Add_DrawItem({
    param($sender,$e)
    $selected=($e.Index -eq $sender.SelectedIndex)
    $backColor=if($selected){$script:C.Accent}else{$script:C.Panel}
    $textColor=if($selected){[Drawing.Color]::White}else{$script:C.Text}
    $backgroundBrush=[Drawing.SolidBrush]::new($backColor)
    $foregroundBrush=[Drawing.SolidBrush]::new($textColor)
    $format=[Drawing.StringFormat]::new()
    try {
        $format.Alignment=[Drawing.StringAlignment]::Center
        $format.LineAlignment=[Drawing.StringAlignment]::Center
        $e.Graphics.FillRectangle($backgroundBrush,$e.Bounds)
        $tabBounds=[Drawing.RectangleF]::new([single]$e.Bounds.X,[single]$e.Bounds.Y,[single]$e.Bounds.Width,[single]$e.Bounds.Height)
        $e.Graphics.DrawString($sender.TabPages[$e.Index].Text.Trim(),$sender.Font,$foregroundBrush,$tabBounds,$format)
        if($selected){
            $pen=[Drawing.Pen]::new($script:C.Accent2,3)
            try {$e.Graphics.DrawLine($pen,$e.Bounds.Left+18,$e.Bounds.Bottom-2,$e.Bounds.Right-18,$e.Bounds.Bottom-2)}
            finally {$pen.Dispose()}
        }
    } finally {
        $format.Dispose()
        $foregroundBrush.Dispose()
        $backgroundBrush.Dispose()
    }
})

# ---------------------------------------------------------------------
# USER PROVISIONING WORKSPACE
# ---------------------------------------------------------------------
$provisionLayout=New-DashboardLayout -Rows 4
$provisionLayout.RowStyles.Clear()
[void]$provisionLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,178))
[void]$provisionLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,245))
[void]$provisionLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,104))
[void]$provisionLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Percent,100))
$provisionTab.Controls.Add($provisionLayout)

$userCards=New-Object Windows.Forms.TableLayoutPanel
$userCards.Dock=[Windows.Forms.DockStyle]::Fill
$userCards.Margin=[Windows.Forms.Padding]::Empty
$userCards.Padding=[Windows.Forms.Padding]::Empty
$userCards.ColumnCount=2
$userCards.RowCount=1
[void]$userCards.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new([Windows.Forms.SizeType]::Percent,50))
[void]$userCards.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new([Windows.Forms.SizeType]::Percent,50))
[void]$userCards.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Percent,100))
$provisionLayout.Controls.Add($userCards,0,0)

# Reference user card.
$refGroup=New-DashboardCard "01  REFERENCE USER"
$userCards.Controls.Add($refGroup,0,0)

$refGroup.Controls.Add((New-Label "Reference UPN" 15 43 88 24))
$script:ReferenceUserBox=New-TextBox 105 39 250
$refGroup.Controls.Add($script:ReferenceUserBox)

$script:FetchReferenceButton=New-Button "Fetch Reference" 365 36 145 34
$script:FetchReferenceButton.Enabled=$false
$refGroup.Controls.Add($script:FetchReferenceButton)

$script:ReferenceInfoLabel=New-Label "No reference user loaded. Enter a UPN and fetch the user's voice settings." 15 81 700 22
$script:ReferenceInfoLabel.ForeColor=$script:C.Muted
$refGroup.Controls.Add($script:ReferenceInfoLabel)

# Target user card.
$targetGroup=New-DashboardCard "02  TARGET USER"
$userCards.Controls.Add($targetGroup,1,0)

$targetGroup.Controls.Add((New-Label "Target UPN" 15 43 75 24))
$script:TargetUserBox=New-TextBox 92 39 180
$targetGroup.Controls.Add($script:TargetUserBox)

$script:FetchTargetButton=New-Button "Fetch Target" 285 36 120 34
$script:FetchTargetButton.Enabled=$false
$targetGroup.Controls.Add($script:FetchTargetButton)

$script:RefreshTargetConfigButton=New-Button "Refresh Config" 415 36 125 34
$script:RefreshTargetConfigButton.Enabled=$false
$targetGroup.Controls.Add($script:RefreshTargetConfigButton)

$script:TargetInfoLabel=New-Label "No target user loaded." 15 72 700 20
$script:TargetInfoLabel.ForeColor=$script:C.Muted
$targetGroup.Controls.Add($script:TargetInfoLabel)

$script:TargetConfigBox=New-Object Windows.Forms.TextBox
$script:TargetConfigBox.Multiline=$true
$script:TargetConfigBox.ReadOnly=$true
$script:TargetConfigBox.ScrollBars=[Windows.Forms.ScrollBars]::Vertical
$script:TargetConfigBox.WordWrap=$true
$script:TargetConfigBox.Font=[Drawing.Font]::new("Consolas",8.5)
$script:TargetConfigBox.Location=[Drawing.Point]::new(15,96)
$script:TargetConfigBox.Size=[Drawing.Size]::new(500,54)
$targetGroup.Controls.Add($script:TargetConfigBox)

# Voice policies and Apply All options.
$policyGroup=New-DashboardCard "03  VOICE POLICIES"
$provisionLayout.Controls.Add($policyGroup,0,1)
$script:PolicyLabels=@{}
$pi=0
foreach($d in $script:PolicyDefinitions){
    $label=New-Label $d.Label 0 0 190 24
    $policyGroup.Controls.Add($label)
    $script:PolicyLabels[$d.Key]=$label
    $combo=New-Combo 0 0 250
    $combo.DropDownStyle=[Windows.Forms.ComboBoxStyle]::DropDown
    $combo.Anchor=[Windows.Forms.AnchorStyles]::Top -bor [Windows.Forms.AnchorStyles]::Left -bor [Windows.Forms.AnchorStyles]::Right
    $policyGroup.Controls.Add($combo)
    $script:PolicyControls[$d.Key]=$combo
    $pi++
}

$script:EnterpriseVoiceCheck=New-Object Windows.Forms.CheckBox
$script:EnterpriseVoiceCheck.Text="Reference: Enterprise Voice enabled"
$script:EnterpriseVoiceCheck.Enabled=$false
$script:EnterpriseVoiceCheck.AutoSize=$false
$script:EnterpriseVoiceCheck.Font=[Drawing.Font]::new("Segoe UI",9)
$script:EnterpriseVoiceCheck.Location=[Drawing.Point]::new(15,154)
$script:EnterpriseVoiceCheck.Size=[Drawing.Size]::new(360,24)
$policyGroup.Controls.Add($script:EnterpriseVoiceCheck)

$script:ApplyPoliciesButton=New-Button "Apply Policies" 325 161 150 34
$policyGroup.Controls.Add($script:ApplyPoliciesButton)

$script:ApplyAllButton=New-Button "Apply All Settings" 485 161 165 34 $script:C.Green
$policyGroup.Controls.Add($script:ApplyAllButton)

$script:IncludePhoneCheck=New-Object Windows.Forms.CheckBox
$script:IncludePhoneCheck.Text="Include phone assignment"
$script:IncludePhoneCheck.Checked=$true
$script:IncludePhoneCheck.AutoSize=$false
$script:IncludePhoneCheck.Font=[Drawing.Font]::new("Segoe UI",9)
$script:IncludePhoneCheck.Location=[Drawing.Point]::new(15,190)
$script:IncludePhoneCheck.Size=[Drawing.Size]::new(195,24)
$policyGroup.Controls.Add($script:IncludePhoneCheck)

$script:IncludeQueuesCheck=New-Object Windows.Forms.CheckBox
$script:IncludeQueuesCheck.Text="Include selected Call Queues"
$script:IncludeQueuesCheck.Checked=$true
$script:IncludeQueuesCheck.AutoSize=$false
$script:IncludeQueuesCheck.Font=[Drawing.Font]::new("Segoe UI",9)
$script:IncludeQueuesCheck.Location=[Drawing.Point]::new(220,190)
$script:IncludeQueuesCheck.Size=[Drawing.Size]::new(250,24)
$policyGroup.Controls.Add($script:IncludeQueuesCheck)

# Phone assignment card.
$phoneGroup=New-DashboardCard "04  PHONE NUMBER ASSIGNMENT"
$provisionLayout.Controls.Add($phoneGroup,0,2)

$phoneGroup.Controls.Add((New-Label "Phone Number" 15 43 92 24))
$script:PhoneNumberBox=New-TextBox 110 39 250
$phoneGroup.Controls.Add($script:PhoneNumberBox)

$phoneGroup.Controls.Add((New-Label "Number Type" 375 43 82 24))
$script:NumberTypeCombo=New-Combo 460 39 155
$script:NumberTypeCombo.DropDownStyle=[Windows.Forms.ComboBoxStyle]::DropDownList
foreach($type in @("CallingPlan","OperatorConnect","DirectRouting")){[void]$script:NumberTypeCombo.Items.Add($type)}
$script:NumberTypeCombo.SelectedItem="DirectRouting"
$phoneGroup.Controls.Add($script:NumberTypeCombo)

$script:AssignNumberButton=New-Button "Assign Number" 630 36 140 34 $script:C.Green
$phoneGroup.Controls.Add($script:AssignNumberButton)

$script:OpenScannerButton=New-Button "Open Number Explorer" 780 36 185 34
$phoneGroup.Controls.Add($script:OpenScannerButton)

$script:ReferencePhoneLabel=New-Label "Reference number: not loaded" 15 76 850 18
$script:ReferencePhoneLabel.ForeColor=$script:C.Muted
$phoneGroup.Controls.Add($script:ReferencePhoneLabel)

# Activity log remains visible on the provisioning workspace.
$logGroup=New-DashboardCard "ACTIVITY & OPERATION LOG"
$provisionLayout.Controls.Add($logGroup,0,3)

$script:LogBox=New-Object Windows.Forms.TextBox
$script:LogBox.Multiline=$true
$script:LogBox.ReadOnly=$true
$script:LogBox.ScrollBars=[Windows.Forms.ScrollBars]::Vertical
$script:LogBox.WordWrap=$false
$script:LogBox.Font=[Drawing.Font]::new("Consolas",8.5)
$script:LogBox.Location=[Drawing.Point]::new(12,37)
$script:LogBox.Size=[Drawing.Size]::new(900,120)
$logGroup.Controls.Add($script:LogBox)

# ---------------------------------------------------------------------
# PHONE NUMBER EXPLORER WORKSPACE
# ---------------------------------------------------------------------
$scannerLayout=New-DashboardLayout -Rows 4
$scannerLayout.RowStyles.Clear()
[void]$scannerLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,28))
[void]$scannerLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,110))
[void]$scannerLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,142))
[void]$scannerLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Percent,100))
$scannerTab.Controls.Add($scannerLayout)

$scannerInfo=New-Label "Find a suffix range or inventory phone numbers already present in your Teams tenant. Unverified numbers are never treated as available." 14 3 1100 22
$scannerInfo.ForeColor=$script:C.Muted
$scannerInfo.Dock=[Windows.Forms.DockStyle]::Fill
$scannerInfo.AutoEllipsis=$true
$scannerInfo.TextAlign=[Drawing.ContentAlignment]::MiddleLeft
$scannerLayout.Controls.Add($scannerInfo,0,0)

# Reference user and country calling-code detection.
$scannerRefGroup=New-DashboardCard "01  REFERENCE USER & COUNTRY DETECTION"
$scannerLayout.Controls.Add($scannerRefGroup,0,1)

$scannerRefGroup.Controls.Add((New-Label "Reference UPN" 15 43 90 24))
$script:ScannerReferenceBox=New-TextBox 108 39 330
$scannerRefGroup.Controls.Add($script:ScannerReferenceBox)

$script:FetchScannerReferenceButton=New-Button "Detect Country Code" 455 36 175 34
$script:FetchScannerReferenceButton.Enabled=$false
$scannerRefGroup.Controls.Add($script:FetchScannerReferenceButton)

$script:ScannerReferencePhone=New-Label "Phone number: not loaded" 15 75 560 20
$script:ScannerReferencePhone.ForeColor=$script:C.Muted
$scannerRefGroup.Controls.Add($script:ScannerReferencePhone)

$script:ScannerCountryPrefixLabel=New-Label "Detected calling code: —" 600 75 390 20 $true
$script:ScannerCountryPrefixLabel.ForeColor=$script:C.Green
$scannerRefGroup.Controls.Add($script:ScannerCountryPrefixLabel)

# Search controls: manual range and tenant inventory remain separate actions.
$scanOptions=New-DashboardCard "02  SEARCH OPTIONS"
$scannerLayout.Controls.Add($scanOptions,0,2)

$scanOptions.Controls.Add((New-Label "RANGE PREFIX" 15 43 90 22 $true))
$script:ScanBaseBox=New-TextBox 108 39 225
$scanOptions.Controls.Add($script:ScanBaseBox)

$scanOptions.Controls.Add((New-Label "START" 350 43 48 22 $true))
$script:ScanStartBox=New-TextBox 400 39 75 "00"
$scanOptions.Controls.Add($script:ScanStartBox)

$scanOptions.Controls.Add((New-Label "END" 490 43 38 22 $true))
$script:ScanEndBox=New-TextBox 530 39 75 "99"
$scanOptions.Controls.Add($script:ScanEndBox)

$script:ScanButton=New-Button "Scan Range" 620 36 125 34 $script:C.Green
$scanOptions.Controls.Add($script:ScanButton)

$script:ScanCustomButton=New-Button "Reset Suffixes" 755 36 130 34
$scanOptions.Controls.Add($script:ScanCustomButton)

$scanOptions.Controls.Add((New-Label "TENANT COUNTRY CODE" 15 92 145 22 $true))
$script:CountryCodeBox=New-TextBox 165 88 125 "+212"
$scanOptions.Controls.Add($script:CountryCodeBox)

$script:TenantInventoryButton=New-Button "Find Tenant Numbers" 310 85 190 34
$scanOptions.Controls.Add($script:TenantInventoryButton)

$script:CancelScanButton=New-Button "Cancel Operation" 510 85 135 34 $script:C.Red
$script:CancelScanButton.Enabled=$false
$scanOptions.Controls.Add($script:CancelScanButton)

$script:ShowAllNumbersCheck=New-Object Windows.Forms.CheckBox
$script:ShowAllNumbersCheck.Text="Show assigned and unverified"
$script:ShowAllNumbersCheck.Checked=$true
$script:ShowAllNumbersCheck.Location=[Drawing.Point]::new(665,91)
$script:ShowAllNumbersCheck.Size=[Drawing.Size]::new(250,24)
$scanOptions.Controls.Add($script:ShowAllNumbersCheck)

# Results grid and compact action/status footer.
$resultsGroup=New-DashboardCard "03  NUMBER INVENTORY"
$scannerLayout.Controls.Add($resultsGroup,0,3)

$script:ScanGrid=New-Object Windows.Forms.DataGridView
$script:ScanGrid.ReadOnly=$true
$script:ScanGrid.AllowUserToAddRows=$false
$script:ScanGrid.AllowUserToDeleteRows=$false
$script:ScanGrid.AllowUserToResizeRows=$false
$script:ScanGrid.MultiSelect=$true
$script:ScanGrid.SelectionMode=[Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$script:ScanGrid.ClipboardCopyMode=[Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText
$script:ScanGrid.AutoSizeColumnsMode=[Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
$script:ScanGrid.RowHeadersVisible=$false
$script:ScanGrid.BackgroundColor=$script:C.Input
$script:ScanGrid.BorderStyle=[Windows.Forms.BorderStyle]::None
$script:ScanGrid.EnableHeadersVisualStyles=$false
$script:ScanGrid.ColumnHeadersDefaultCellStyle.BackColor=$script:C.Surface
$script:ScanGrid.ColumnHeadersDefaultCellStyle.ForeColor=$script:C.Text
$script:ScanGrid.ColumnHeadersDefaultCellStyle.Font=[Drawing.Font]::new("Segoe UI Semibold",9,[Drawing.FontStyle]::Bold)
$script:ScanGrid.DefaultCellStyle.Font=[Drawing.Font]::new("Segoe UI",9)
$script:ScanGrid.RowTemplate.Height=28
$script:ScanGrid.AlternatingRowsDefaultCellStyle.BackColor=$script:C.Surface
[void]$script:ScanGrid.Columns.Add("Number","Phone Number")
[void]$script:ScanGrid.Columns.Add("State","Availability")
[void]$script:ScanGrid.Columns.Add("Owner","Assigned To")
[void]$script:ScanGrid.Columns.Add("Details","Assignment Details")
$script:ScanGrid.Columns["Number"].FillWeight=24
$script:ScanGrid.Columns["State"].FillWeight=15
$script:ScanGrid.Columns["Owner"].FillWeight=34
$script:ScanGrid.Columns["Details"].FillWeight=27
$script:ScanGrid.Columns["Number"].MinimumWidth=145
$script:ScanGrid.Columns["State"].MinimumWidth=105
$script:ScanGrid.Columns["Owner"].MinimumWidth=210
$script:ScanGrid.Columns["Details"].MinimumWidth=190
$resultsGroup.Controls.Add($script:ScanGrid)

$script:ScanTotalLabel=New-Label "Total: 0" 15 0 115 22 $true
$resultsGroup.Controls.Add($script:ScanTotalLabel)
$script:ScanAssignedLabel=New-Label "Assigned: 0" 135 0 130 22 $true
$script:ScanAssignedLabel.ForeColor=$script:C.Red
$resultsGroup.Controls.Add($script:ScanAssignedLabel)
$script:ScanAvailableLabel=New-Label "Available: 0" 270 0 140 22 $true
$script:ScanAvailableLabel.ForeColor=$script:C.Green
$resultsGroup.Controls.Add($script:ScanAvailableLabel)
$script:ScanOtherLabel=New-Label "Other / Unverified: 0" 415 0 210 22 $true
$script:ScanOtherLabel.ForeColor=$script:C.Orange
$resultsGroup.Controls.Add($script:ScanOtherLabel)

$script:RecheckScanButton=New-Button "Recheck" 0 0 105 31
$resultsGroup.Controls.Add($script:RecheckScanButton)
$script:ExportScanButton=New-Button "Export" 0 0 95 31
$resultsGroup.Controls.Add($script:ExportScanButton)
$script:ClearScanButton=New-Button "Clear" 0 0 85 31 ([Drawing.Color]::FromArgb(105,115,125))
$resultsGroup.Controls.Add($script:ClearScanButton)

$script:ScanProgress=New-Object Windows.Forms.ProgressBar
$script:ScanProgress.Visible=$false
$resultsGroup.Controls.Add($script:ScanProgress)

$script:ScanProgressLabel=New-Label "Ready. Double-click an available number to select it for assignment." 15 0 1000 18
$script:ScanProgressLabel.ForeColor=$script:C.Muted
$resultsGroup.Controls.Add($script:ScanProgressLabel)

# ---------------------------------------------------------------------
# CALL QUEUE MANAGEMENT WORKSPACE
# ---------------------------------------------------------------------
$queueLayout=New-DashboardLayout -Rows 2
$queueLayout.RowStyles.Clear()
[void]$queueLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Absolute,110))
[void]$queueLayout.RowStyles.Add([Windows.Forms.RowStyle]::new([Windows.Forms.SizeType]::Percent,100))
$queueTab.Controls.Add($queueLayout)

$queueTop=New-DashboardCard "01  TARGET USER & QUEUE ACTIONS"
$queueLayout.Controls.Add($queueTop,0,0)

$queueTop.Controls.Add((New-Label "Target UPN" 15 43 78 24))
$script:QueueTargetBox=New-TextBox 98 39 340
$queueTop.Controls.Add($script:QueueTargetBox)

$script:LoadQueuesButton=New-Button "Load Queues" 455 36 135 34
$script:LoadQueuesButton.Enabled=$false
$queueTop.Controls.Add($script:LoadQueuesButton)

$script:AddToQueuesButton=New-Button "Add Target to Selected Queues" 605 36 245 34 $script:C.Green
$queueTop.Controls.Add($script:AddToQueuesButton)

$script:QueueCountLabel=New-Label "No Call Queues loaded." 15 76 700 18
$script:QueueCountLabel.ForeColor=$script:C.Muted
$queueTop.Controls.Add($script:QueueCountLabel)

$queueListGroup=New-DashboardCard "02  AVAILABLE CALL QUEUES"
$queueLayout.Controls.Add($queueListGroup,0,1)

$queueListGroup.Controls.Add((New-Label "Search queues" 15 43 92 24))
$script:QueueSearchBox=New-TextBox 110 39 500
$queueListGroup.Controls.Add($script:QueueSearchBox)

$script:QueueList=New-Object Windows.Forms.CheckedListBox
$script:QueueList.CheckOnClick=$true
$script:QueueList.Font=[Drawing.Font]::new("Segoe UI",9)
$script:QueueList.HorizontalScrollbar=$true
$script:QueueList.IntegralHeight=$false
$script:QueueList.BorderStyle=[Windows.Forms.BorderStyle]::FixedSingle
$queueListGroup.Controls.Add($script:QueueList)

$script:SelectAllQueuesButton=New-Button "Select All" 15 0 120 32
$queueListGroup.Controls.Add($script:SelectAllQueuesButton)

$script:ClearQueueSelectionButton=New-Button "Clear Selection" 145 0 145 32 ([Drawing.Color]::FromArgb(105,115,125))
$queueListGroup.Controls.Add($script:ClearQueueSelectionButton)

# Persistent application status bar.
$statusPanel=New-Object Windows.Forms.Panel
$statusPanel.Dock=[Windows.Forms.DockStyle]::Fill
$statusPanel.BackColor=$script:C.Surface
$root.Controls.Add($statusPanel,0,3)

$script:StatusLabel=New-Object Windows.Forms.ToolStripStatusLabel
$script:StatusLabel.Text="Ready"
$script:StatusLabel.ForeColor=$script:C.Text
$statusStrip=New-Object Windows.Forms.StatusStrip
$statusStrip.Dock=[Windows.Forms.DockStyle]::Fill
$statusStrip.SizingGrip=$false
[void]$statusStrip.Items.Add($script:StatusLabel)
$statusPanel.Controls.Add($statusStrip)

# Theme and responsive geometry.
function Update-VoiceDashboardLayout {
    if(-not $form -or $form.IsDisposed){return}

    $headerWidth=$header.ClientSize.Width
    $themeLabel.Location=[Drawing.Point]::new([Math]::Max(760,$headerWidth-300),17)
    $themePicker.Location=[Drawing.Point]::new([Math]::Max(845,$headerWidth-205),13)
    $script:ConnectionInfo.Width=[Math]::Max(500,$cp.ClientSize.Width-36)

    # Provisioning: user cards share the top row.
    $rw=$refGroup.ClientSize.Width
    if($rw -gt 100){
        $refBoxWidth=[Math]::Max(150,$rw-320)
        $script:ReferenceUserBox.SetBounds(105,39,$refBoxWidth,27)
        $script:FetchReferenceButton.SetBounds($rw-190,36,165,34)
        $script:ReferenceInfoLabel.SetBounds(15,79,$rw-30,22)
    }

    $tw=$targetGroup.ClientSize.Width
    if($tw -gt 100){
        $targetBoxWidth=[Math]::Max(130,$tw-390)
        $script:TargetUserBox.SetBounds(92,39,$targetBoxWidth,27)
        $script:FetchTargetButton.SetBounds($tw-285,36,120,34)
        $script:RefreshTargetConfigButton.SetBounds($tw-155,36,140,34)
        $script:TargetInfoLabel.SetBounds(15,72,$tw-30,20)
        $script:TargetConfigBox.SetBounds(15,96,$tw-30,[Math]::Max(42,$targetGroup.ClientSize.Height-108))
    }

    # Policy selectors reflow into two equal columns.
    $policyWidth=$policyGroup.ClientSize.Width
    if($policyWidth -gt 100){
        $half=[int][Math]::Floor(($policyWidth-42)/2)
        for($i=0;$i -lt $script:PolicyDefinitions.Count;$i++){
            $d=$script:PolicyDefinitions[$i]
            $column=if($i -lt 3){0}else{1}
            $row=if($column -eq 0){$i}else{$i-3}
            $base=if($column -eq 0){15}else{[int]($half+25)}
            $fieldY=41+($row*36)
            $labelWidth=195
            $comboWidth=[Math]::Max(150,$half-215)
            $script:PolicyLabels[$d.Key].SetBounds($base,$fieldY,$labelWidth,24)
            $script:PolicyControls[$d.Key].SetBounds($base+$labelWidth,$fieldY-3,$comboWidth,28)
        }
        $script:EnterpriseVoiceCheck.SetBounds(15,154,360,24)
        $script:IncludePhoneCheck.SetBounds(15,190,195,24)
        $script:IncludeQueuesCheck.SetBounds(220,190,250,24)
        $script:ApplyPoliciesButton.SetBounds([Math]::Max(490,$policyWidth-345),184,145,34)
        $script:ApplyAllButton.SetBounds([Math]::Max(645,$policyWidth-185),184,170,34)
    }

    # Phone assignment row.
    $phoneWidth=$phoneGroup.ClientSize.Width
    if($phoneWidth -gt 100){
        $phoneInputWidth=[Math]::Min(280,[Math]::Max(190,[int]($phoneWidth*0.22)))
        $script:PhoneNumberBox.SetBounds(110,39,$phoneInputWidth,27)
        $typeX=125+$phoneInputWidth+125
        $script:NumberTypeCombo.SetBounds($typeX,39,150,27)
        $typeLabel=$phoneGroup.Controls | Where-Object {$_ -is [Windows.Forms.Label] -and $_.Text -eq "Number Type"} | Select-Object -First 1
        if($typeLabel){$typeLabel.SetBounds($typeX-88,43,82,24)}
        $assignX=$typeX+165
        $script:AssignNumberButton.SetBounds($assignX,36,135,34)
        $script:OpenScannerButton.SetBounds($assignX+145,36,190,34)
        $script:ReferencePhoneLabel.SetBounds(15,73,$phoneWidth-30,18)
    }

    $logWidth=$logGroup.ClientSize.Width
    $logHeight=$logGroup.ClientSize.Height
    $script:LogBox.SetBounds(12,37,$logWidth-24,[Math]::Max(55,$logHeight-48))

    # Number explorer: fixed-height search cards, flexible results area.
    $scannerRefWidth=$scannerRefGroup.ClientSize.Width
    if($scannerRefWidth -gt 100){
        $script:ScannerReferenceBox.SetBounds(108,39,[Math]::Max(180,[Math]::Min(360,$scannerRefWidth-570)),27)
        $script:FetchScannerReferenceButton.SetBounds([Math]::Max(485,$scannerRefWidth-420),36,175,34)
        $script:ScannerReferencePhone.SetBounds(15,75,[Math]::Min(560,$scannerRefWidth-460),20)
        $script:ScannerCountryPrefixLabel.SetBounds([Math]::Max(590,$scannerRefWidth-430),75,410,20)
    }

    $optionWidth=$scanOptions.ClientSize.Width
    if($optionWidth -gt 100){
        $script:ScanBaseBox.SetBounds(108,39,[Math]::Min(225,[Math]::Max(145,$optionWidth-870)),27)
        $script:ScanStartBox.SetBounds(400,39,75,27)
        $script:ScanEndBox.SetBounds(530,39,75,27)
        $script:ScanButton.SetBounds(620,36,125,34)
        $script:ScanCustomButton.SetBounds(755,36,130,34)
        $script:CountryCodeBox.SetBounds(165,88,125,27)
        $script:TenantInventoryButton.SetBounds(310,85,190,34)
        $script:CancelScanButton.SetBounds(510,85,135,34)
        $script:ShowAllNumbersCheck.SetBounds([Math]::Max(665,$optionWidth-290),91,270,24)
    }

    $resultsWidth=$resultsGroup.ClientSize.Width
    $resultsHeight=$resultsGroup.ClientSize.Height
    if($resultsWidth -gt 100 -and $resultsHeight -gt 100){
        $gridHeight=[Math]::Max(100,$resultsHeight-133)
        $script:ScanGrid.SetBounds(12,38,$resultsWidth-24,$gridHeight)
        $statsY=$resultsHeight-87
        $script:ScanTotalLabel.SetBounds(15,$statsY,115,22)
        $script:ScanAssignedLabel.SetBounds(135,$statsY,130,22)
        $script:ScanAvailableLabel.SetBounds(270,$statsY,140,22)
        $script:ScanOtherLabel.SetBounds(415,$statsY,210,22)
        $script:RecheckScanButton.SetBounds([Math]::Max(650,$resultsWidth-365),$statsY-4,105,31)
        $script:ExportScanButton.SetBounds([Math]::Max(760,$resultsWidth-250),$statsY-4,95,31)
        $script:ClearScanButton.SetBounds([Math]::Max(860,$resultsWidth-145),$statsY-4,85,31)
        $script:ScanProgress.SetBounds(15,$resultsHeight-48,$resultsWidth-30,12)
        $script:ScanProgressLabel.SetBounds(15,$resultsHeight-31,$resultsWidth-30,18)
    }

    # Queue workspace: search and selection controls remain visible.
    $queueTopWidth=$queueTop.ClientSize.Width
    if($queueTopWidth -gt 100){
        $script:QueueTargetBox.SetBounds(98,39,[Math]::Max(180,[Math]::Min(360,$queueTopWidth-680)),27)
        $script:LoadQueuesButton.SetBounds([Math]::Max(470,$queueTopWidth-500),36,135,34)
        $script:AddToQueuesButton.SetBounds([Math]::Max(620,$queueTopWidth-350),36,260,34)
        $script:QueueCountLabel.SetBounds(15,76,$queueTopWidth-30,18)
    }

    $queueWidth=$queueListGroup.ClientSize.Width
    $queueHeight=$queueListGroup.ClientSize.Height
    if($queueWidth -gt 100 -and $queueHeight -gt 100){
        $script:QueueSearchBox.SetBounds(110,39,$queueWidth-130,27)
        $script:QueueList.SetBounds(15,75,$queueWidth-30,[Math]::Max(100,$queueHeight-135))
        $script:SelectAllQueuesButton.SetBounds(15,$queueHeight-50,120,32)
        $script:ClearQueueSelectionButton.SetBounds(145,$queueHeight-50,145,32)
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
