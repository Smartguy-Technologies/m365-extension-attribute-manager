#Requires -Version 5.1
<#
.SYNOPSIS
    M365 Extension Attribute Manager -- WPF GUI
.DESCRIPTION
    Manages extensionAttribute1-15 on M365 users via Microsoft Graph.
    Requires the M365ExtensionAttributes module (loaded from same folder).
    Must run on an STA thread: powershell -STA -File <script>
#>

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

#region === MODULE IMPORT ===

if (-not (Get-Module -Name M365ExtensionAttributes)) {
    try {
        $psd1 = Join-Path $PSScriptRoot 'M365ExtensionAttributes.psd1'
        if (Test-Path $psd1) {
            Import-Module $psd1 -ErrorAction Stop
        } else {
            Import-Module M365ExtensionAttributes -ErrorAction Stop
        }
    } catch {
        [System.Windows.MessageBox]::Show(
            "Could not load M365ExtensionAttributes module.`n`n$($_.Exception.Message)",
            'Module Error',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Error
        ) | Out-Null
        return
    }
}

#endregion

#region === MAIN WINDOW XAML ===

[xml]$MainXaml = @'
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    Title="M365 Extension Attribute Manager"
    Width="1220" Height="760"
    MinWidth="1020" MinHeight="640"
    WindowStartupLocation="CenterScreen">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Cursor"  Value="Hand"/>
      <Setter Property="Padding" Value="8,3"/>
    </Style>
    <Style TargetType="GroupBox">
      <Setter Property="Padding" Value="6,4"/>
      <Setter Property="Margin"  Value="0"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="Foreground"        Value="#AAAAAA"/>
      <Setter Property="FontStyle"         Value="Italic"/>
      <Setter Property="IsHitTestVisible"  Value="False"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Margin"            Value="7,0,0,0"/>
    </Style>
    <Style x:Key="Input" TargetType="TextBox">
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Padding" Value="4,0"/>
      <Setter Property="Height"  Value="26"/>
    </Style>
    <Style TargetType="DataGridColumnHeader">
      <Setter Property="FontWeight"      Value="SemiBold"/>
      <Setter Property="Background"      Value="#F0F2F5"/>
      <Setter Property="Padding"         Value="6,4"/>
      <Setter Property="BorderBrush"     Value="#DDDDDD"/>
      <Setter Property="BorderThickness" Value="0,0,1,1"/>
    </Style>
  </Window.Resources>
  <DockPanel>

    <!-- Toolbar -->
    <Border DockPanel.Dock="Top" Background="#0078D4" Height="48">
      <Grid Margin="14,0">
        <TextBlock Text="M365 Extension Attribute Manager"
                   Foreground="White" FontSize="14" FontWeight="Bold"
                   VerticalAlignment="Center"/>
        <StackPanel HorizontalAlignment="Right" Orientation="Horizontal"
                    VerticalAlignment="Center">
          <TextBlock x:Name="ConnStatusLbl" Text="[*] Disconnected"
                     Foreground="#FFB4B4" VerticalAlignment="Center"
                     Margin="0,0,14,0"/>
          <Button x:Name="ConnectBtn" Content="Connect"
                  Foreground="White" Background="Transparent"
                  BorderBrush="White" Width="90" Height="28"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- Status bar -->
    <Border DockPanel.Dock="Bottom" Background="#F0F0F0"
            BorderBrush="#DDDDDD" BorderThickness="0,1,0,0" Height="26">
      <TextBlock x:Name="StatusLbl" Text="Ready"
                 VerticalAlignment="Center" Margin="8,0"/>
    </Border>

    <!-- Main columns -->
    <Grid>
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="490" MinWidth="380"/>
        <ColumnDefinition Width="5"/>
        <ColumnDefinition Width="*"   MinWidth="400"/>
      </Grid.ColumnDefinitions>

      <!-- LEFT PANEL -->
      <DockPanel Grid.Column="0" Margin="8,8,4,8">

        <GroupBox DockPanel.Dock="Top" Header="Search / Look Up"
                  Margin="0,0,0,8" Padding="2,4">
          <TabControl BorderThickness="0" Background="Transparent" Padding="4,4,4,4">

            <!-- TAB 1: By Attribute -->
            <TabItem Header="By Attribute" Padding="8,2">
              <StackPanel Margin="0,6,0,0">
                <Grid Margin="0,0,0,6">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="46"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="62"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Value:" VerticalAlignment="Center" FontWeight="Normal"/>
                  <Grid Grid.Column="1" Margin="4,0,8,0">
                    <TextBox x:Name="SearchValueBox" Style="{StaticResource Input}"/>
                    <TextBlock x:Name="SearchValueHint" Text="Attribute value (wildcards ok)"
                               Style="{StaticResource Hint}"/>
                  </Grid>
                  <TextBlock Grid.Column="2" Text="Slot:" VerticalAlignment="Center"
                             Margin="0,0,6,0" FontWeight="Normal"/>
                  <ComboBox x:Name="SlotCombo" Grid.Column="3" Height="26"
                            VerticalContentAlignment="Center" Margin="0,0,8,0"/>
                  <Button x:Name="SearchBtn" Grid.Column="4" Content="Search" Width="72" Height="26"/>
                </Grid>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="46"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="User:" VerticalAlignment="Center" FontWeight="Normal"/>
                  <Grid Grid.Column="1" Margin="4,0,8,0">
                    <TextBox x:Name="UserLookupBox" Style="{StaticResource Input}"/>
                    <TextBlock x:Name="UserLookupHint" Text="UPN or Object ID"
                               Style="{StaticResource Hint}"/>
                  </Grid>
                  <Button x:Name="GetUserBtn" Grid.Column="2"
                          Content="Get User" Width="82" Height="26" Margin="0,0,8,0"/>
                  <Button x:Name="ClearBtn" Grid.Column="3" Content="Clear" Width="58" Height="26"/>
                </Grid>
              </StackPanel>
            </TabItem>

            <!-- TAB 2: By User (name/UPN search or get all) -->
            <TabItem Header="By User" Padding="8,2">
              <StackPanel Margin="0,6,0,0">
                <Grid Margin="0,0,0,6">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="120"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <Grid Grid.Column="0" Margin="0,0,8,0">
                    <TextBox x:Name="UserSearchBox" Style="{StaticResource Input}"/>
                    <TextBlock x:Name="UserSearchHint" Text="Filter by name or UPN (optional)"
                               Style="{StaticResource Hint}"/>
                  </Grid>
                  <Button x:Name="SearchUsersBtn" Grid.Column="1"
                          Content="Search Users" Width="96" Height="26" Margin="0,0,8,0"/>
                  <Button x:Name="GetAllUsersBtn" Grid.Column="2"
                          Content="Get All..." Width="76" Height="26" Margin="0,0,8,0"/>
                  <ComboBox x:Name="UserAttrSlotCombo" Grid.Column="3" Height="26"
                            VerticalContentAlignment="Center" Margin="0,0,8,0"/>
                  <Button x:Name="GetAttrBtn" Grid.Column="4" Content="Get Attr" Width="82" Height="26"/>
                </Grid>
                <TextBlock Text="Results load into the grid below. Select rows then use Bulk buttons."
                           Foreground="#909090" FontSize="9" Margin="0,2,0,0"/>
              </StackPanel>
            </TabItem>

            <!-- TAB 3: Paste List -->
            <TabItem Header="Paste List" Padding="8,2">
              <DockPanel Margin="0,6,0,0">
                <Grid DockPanel.Dock="Bottom" Margin="0,6,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="One UPN or Object ID per line."
                             Foreground="#909090" FontSize="9" VerticalAlignment="Center"/>
                  <Button x:Name="LoadPastedBtn" Grid.Column="1"
                          Content="Load Users" Width="90" Height="26"/>
                </Grid>
                <TextBox x:Name="PasteListBox" AcceptsReturn="True" AcceptsTab="False"
                         VerticalScrollBarVisibility="Auto" TextWrapping="NoWrap"
                         Height="58" FontFamily="Consolas" FontSize="10"
                         VerticalContentAlignment="Top" Padding="4,4"/>
              </DockPanel>
            </TabItem>

          </TabControl>
        </GroupBox>

        <!-- Bulk buttons -->
        <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="0,6,0,0">
          <Button x:Name="BulkAddBtn"    Content="Bulk Add..."    Width="94"  Height="26" Margin="0,0,8,0"/>
          <Button x:Name="BulkSetBtn"    Content="Bulk Set..."    Width="90"  Height="26" Margin="0,0,8,0"/>
          <Button x:Name="BulkRemoveBtn" Content="Bulk Remove..." Width="110" Height="26" Margin="0,0,14,0"/>
          <TextBlock x:Name="SelCountLbl" Text="0 selected"
                     Foreground="Gray" VerticalAlignment="Center"/>
        </StackPanel>

        <!-- Results grid -->
        <GroupBox Header="Search Results  (double-click to load user)"
                  Margin="0,8,0,0" Padding="0">
          <DataGrid x:Name="ResultsGrid"
                    AutoGenerateColumns="False" IsReadOnly="True"
                    SelectionMode="Extended" SelectionUnit="FullRow"
                    CanUserAddRows="False" CanUserDeleteRows="False"
                    RowHeaderWidth="0" BorderThickness="0"
                    GridLinesVisibility="Horizontal"
                    HorizontalGridLinesBrush="#EEEEEE"
                    RowBackground="White" AlternatingRowBackground="#F5F8FF">
            <DataGrid.Columns>
              <DataGridTextColumn Header="User Principal Name" Binding="{Binding UPN}"         Width="3*"/>
              <DataGridTextColumn Header="Display Name"        Binding="{Binding DisplayName}" Width="2*"/>
              <DataGridTextColumn Header="Slot"                Binding="{Binding Slot}"        Width="55"/>
              <DataGridTextColumn Header="Value"               Binding="{Binding Value}"       Width="2*"/>
            </DataGrid.Columns>
          </DataGrid>
        </GroupBox>
      </DockPanel>

      <!-- GridSplitter -->
      <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch"
                    Background="#DDDDDD" ShowsPreview="True"/>

      <!-- RIGHT PANEL -->
      <DockPanel Grid.Column="2" Margin="4,8,8,8">

        <GroupBox DockPanel.Dock="Top" Header="Selected User"
                  Margin="0,0,0,8" Padding="8,6" Height="80">
          <Grid>
            <StackPanel VerticalAlignment="Center">
              <TextBlock x:Name="DisplayNameLbl" Text="No user selected"
                         FontWeight="Bold" FontSize="12"/>
              <TextBlock x:Name="UpnLbl" Foreground="#606060"
                         FontSize="10" Margin="0,3,0,0" FontWeight="Normal"/>
            </StackPanel>
            <StackPanel HorizontalAlignment="Right" Orientation="Horizontal"
                        VerticalAlignment="Center">
              <Button x:Name="RefreshBtn"  Content="Refresh"     Width="72" Height="26"
                      IsEnabled="False" Margin="0,0,8,0"/>
              <Button x:Name="OptimizeBtn" Content="Optimize..." Width="84" Height="26"
                      IsEnabled="False"/>
            </StackPanel>
          </Grid>
        </GroupBox>

        <GroupBox Header="Extension Attributes  (edit Value inline, press Save)"
                  Padding="4">
          <DockPanel>
            <!-- Add row (bottom) -->
            <Grid DockPanel.Dock="Bottom" Margin="2,8,2,2">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="Auto"/>
              </Grid.ColumnDefinitions>
              <Grid Grid.Column="0" Margin="0,0,8,0">
                <TextBox x:Name="AddValueBox" Style="{StaticResource Input}" IsEnabled="False"/>
                <TextBlock x:Name="AddValueHint"
                           Text="New value -- adds to next available slot..."
                           Style="{StaticResource Hint}"/>
              </Grid>
              <Button x:Name="AddAttrBtn" Grid.Column="1"
                      Content="Add" Width="64" Height="26" IsEnabled="False"/>
            </Grid>
            <!-- Column headers -->
            <Grid DockPanel.Dock="Top" Background="#F0F2F5"
                  Margin="2,4,2,0" Height="24">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="152"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="58"/>
                <ColumnDefinition Width="58"/>
              </Grid.ColumnDefinitions>
              <TextBlock Grid.Column="0" Text="Slot"  FontWeight="SemiBold"
                         VerticalAlignment="Center" Margin="8,0,0,0"/>
              <TextBlock Grid.Column="1" Text="Value" FontWeight="SemiBold"
                         VerticalAlignment="Center" Margin="4,0,0,0"/>
            </Grid>
            <!-- Rows -->
            <Border BorderBrush="#CCCCCC" BorderThickness="1" Margin="2,0,2,0">
              <ScrollViewer VerticalScrollBarVisibility="Auto"
                            HorizontalScrollBarVisibility="Disabled">
                <StackPanel x:Name="AttrsPanel" Background="White"/>
              </ScrollViewer>
            </Border>
          </DockPanel>
        </GroupBox>
      </DockPanel>
    </Grid>
  </DockPanel>
</Window>
'@

#endregion

#region === LOAD WINDOW ===

try {
    $reader = New-Object System.Xml.XmlNodeReader $MainXaml
    $window = [System.Windows.Markup.XamlReader]::Load($reader)
} catch {
    [System.Windows.MessageBox]::Show("XAML load failed: $_", 'XAML Error') | Out-Null
    return
}

function Get-Ctrl { param($n) $window.FindName($n) }

$ConnStatusLbl   = Get-Ctrl 'ConnStatusLbl'
$ConnectBtn      = Get-Ctrl 'ConnectBtn'
$StatusLbl       = Get-Ctrl 'StatusLbl'
$SearchValueBox  = Get-Ctrl 'SearchValueBox'
$SearchValueHint = Get-Ctrl 'SearchValueHint'
$SlotCombo       = Get-Ctrl 'SlotCombo'
$SearchBtn       = Get-Ctrl 'SearchBtn'
$UserLookupBox   = Get-Ctrl 'UserLookupBox'
$UserLookupHint  = Get-Ctrl 'UserLookupHint'
$GetUserBtn      = Get-Ctrl 'GetUserBtn'
$ClearBtn        = Get-Ctrl 'ClearBtn'
$ResultsGrid     = Get-Ctrl 'ResultsGrid'
$SearchUsersBtn  = Get-Ctrl 'SearchUsersBtn'
$GetAllUsersBtn  = Get-Ctrl 'GetAllUsersBtn'
$LoadPastedBtn   = Get-Ctrl 'LoadPastedBtn'
$PasteListBox    = Get-Ctrl 'PasteListBox'
$BulkAddBtn      = Get-Ctrl 'BulkAddBtn'
$BulkSetBtn      = Get-Ctrl 'BulkSetBtn'
$BulkRemoveBtn   = Get-Ctrl 'BulkRemoveBtn'
$SelCountLbl     = Get-Ctrl 'SelCountLbl'
$UserSearchBox   = Get-Ctrl 'UserSearchBox'
$UserAttrSlotCombo = Get-Ctrl 'UserAttrSlotCombo'
$GetAttrBtn      = Get-Ctrl 'GetAttrBtn'
$DisplayNameLbl  = Get-Ctrl 'DisplayNameLbl'
$UpnLbl          = Get-Ctrl 'UpnLbl'
$RefreshBtn      = Get-Ctrl 'RefreshBtn'
$OptimizeBtn     = Get-Ctrl 'OptimizeBtn'
$AddValueBox     = Get-Ctrl 'AddValueBox'
$AddValueHint    = Get-Ctrl 'AddValueHint'
$AddAttrBtn      = Get-Ctrl 'AddAttrBtn'
$AttrsPanel      = Get-Ctrl 'AttrsPanel'

#endregion

#region === SLOT COMBO ===

$SlotCombo.Items.Add('Any') | Out-Null
1..15 | ForEach-Object { $SlotCombo.Items.Add("EA$_") | Out-Null }
$SlotCombo.SelectedIndex = 0

$UserAttrSlotCombo.Items.Add('Select slot') | Out-Null
1..15 | ForEach-Object { $UserAttrSlotCombo.Items.Add("EA$_") | Out-Null }
$UserAttrSlotCombo.SelectedIndex = 0

#endregion

#region === STATE ===

$script:currentUserId  = $null
$script:currentUserUpn = $null
$script:isConnected    = $false
$script:attrValueBoxes = @{}

#endregion

#region === BUILD ATTRIBUTE ROWS ===

$stripeColor = [System.Windows.Media.Color]::FromRgb(245, 248, 255)

for ($i = 1; $i -le 15; $i++) {

    $row        = New-Object System.Windows.Controls.Grid
    $row.Height = 30
    if ($i % 2 -eq 0) {
        $brush = New-Object System.Windows.Media.SolidColorBrush $stripeColor
        $row.Background = $brush
    }

    # Column definitions: fixed | star | fixed | fixed
    $widths = @(152, -1, 58, 58)   # -1 signals Star
    foreach ($w in $widths) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = if ($w -eq -1) {
            [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star)
        } else {
            [System.Windows.GridLength]::new($w)
        }
        $row.ColumnDefinitions.Add($cd)
    }

    $slotLbl = New-Object System.Windows.Controls.TextBlock
    $slotLbl.Text              = "extensionAttribute$i"
    $slotLbl.Foreground        = [System.Windows.Media.Brushes]::DimGray
    $slotLbl.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $slotLbl.Margin            = New-Object System.Windows.Thickness(8,0,0,0)
    [System.Windows.Controls.Grid]::SetColumn($slotLbl, 0)

    $vbox = New-Object System.Windows.Controls.TextBox
    $vbox.VerticalContentAlignment = [System.Windows.VerticalAlignment]::Center
    $vbox.Padding         = New-Object System.Windows.Thickness(4,0,4,0)
    $vbox.Margin          = New-Object System.Windows.Thickness(4,2,4,2)
    $vbox.Tag             = $i
    $vbox.BorderThickness = New-Object System.Windows.Thickness(1)
    [System.Windows.Controls.Grid]::SetColumn($vbox, 1)

    $saveBtn          = New-Object System.Windows.Controls.Button
    $saveBtn.Content  = 'Save'
    $saveBtn.Margin   = New-Object System.Windows.Thickness(2,3,2,3)
    $saveBtn.Tag      = $i
    $saveBtn.Cursor   = [System.Windows.Input.Cursors]::Hand
    $saveBtn.FontSize = 10
    [System.Windows.Controls.Grid]::SetColumn($saveBtn, 2)

    $clearBtn          = New-Object System.Windows.Controls.Button
    $clearBtn.Content  = 'Clear'
    $clearBtn.Margin   = New-Object System.Windows.Thickness(0,3,4,3)
    $clearBtn.Tag      = $i
    $clearBtn.Cursor   = [System.Windows.Input.Cursors]::Hand
    $clearBtn.FontSize = 10
    [System.Windows.Controls.Grid]::SetColumn($clearBtn, 3)

    $row.Children.Add($slotLbl)  | Out-Null
    $row.Children.Add($vbox)     | Out-Null
    $row.Children.Add($saveBtn)  | Out-Null
    $row.Children.Add($clearBtn) | Out-Null
    $AttrsPanel.Children.Add($row) | Out-Null

    $script:attrValueBoxes[$i] = $vbox

    # Save -- sender.Tag carries slot number, avoiding closure capture
    $saveBtn.Add_Click({
        param($s, $e)
        if (-not $script:currentUserId) { return }
        $slot = [int]$s.Tag
        $val  = $script:attrValueBoxes[$slot].Text.Trim()
        if ($val -eq '') { Set-Status 'Value cannot be empty. Use Clear to remove.' Orange; return }
        try {
            Set-M365ExtensionAttribute -UserId $script:currentUserId `
                -AttributeNumber $slot -Value $val -AllowOverwrite | Out-Null
            Set-Status "Saved extensionAttribute$slot = '$val'" Green
            Load-UserAttrs -UserId $script:currentUserId
        } catch { Set-Status "Save failed: $($_.Exception.Message)" Red }
    })

    $clearBtn.Add_Click({
        param($s, $e)
        if (-not $script:currentUserId) { return }
        $slot     = [int]$s.Tag
        $existing = $script:attrValueBoxes[$slot].Text.Trim()
        if ($existing -eq '') { Set-Status "Slot $slot is already empty." Orange; return }
        $r = [System.Windows.MessageBox]::Show(
            "Remove extensionAttribute$slot ('$existing') and shift remaining left?",
            'Confirm Remove',
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning)
        if ($r -ne [System.Windows.MessageBoxResult]::Yes) { return }
        try {
            Remove-M365ExtensionAttribute -UserId $script:currentUserId `
                -AttributeNumber $slot | Out-Null
            Set-Status "Removed extensionAttribute$slot." Green
            Load-UserAttrs -UserId $script:currentUserId
        } catch { Set-Status "Remove failed: $($_.Exception.Message)" Red }
    })
}

#endregion

#region === HELPERS ===

function Set-Status {
    param([string]$Msg, [string]$Color = 'Black')
    $StatusLbl.Text = $Msg
    $StatusLbl.Foreground = switch ($Color) {
        'Green'  { [System.Windows.Media.Brushes]::DarkGreen  }
        'Red'    { [System.Windows.Media.Brushes]::Crimson     }
        'Orange' { [System.Windows.Media.Brushes]::DarkOrange  }
        default  { [System.Windows.Media.Brushes]::Black       }
    }
}

function Update-ConnUI {
    try {
        $ctx = Get-MgContext
        if ($ctx) {
            $script:isConnected       = $true
            $ConnStatusLbl.Text       = "[*] $($ctx.Account)"
            $ConnStatusLbl.Foreground = New-Object System.Windows.Media.SolidColorBrush(
                [System.Windows.Media.Color]::FromRgb(144,238,144))
            $ConnectBtn.Content       = 'Reconnect'
            Set-Status "Connected as $($ctx.Account)" Green
        } else {
            $script:isConnected       = $false
            $ConnStatusLbl.Text       = '[*] Disconnected'
            $ConnStatusLbl.Foreground = New-Object System.Windows.Media.SolidColorBrush(
                [System.Windows.Media.Color]::FromRgb(255,180,180))
            $ConnectBtn.Content       = 'Connect'
        }
    } catch { $script:isConnected = $false }
}

function Assert-Conn {
    if (-not $script:isConnected) {
        [System.Windows.MessageBox]::Show('Please connect to Microsoft Graph first.',
            'Not Connected', [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return $false
    }
    return $true
}

function Load-UserAttrs {
    param([string]$UserId)
    try {
        Set-Status "Loading $UserId ..."
        $data = Get-M365ExtensionAttributes -UserId $UserId

        $script:currentUserId  = $data.Id
        $script:currentUserUpn = $data.UserPrincipalName

        $DisplayNameLbl.Text   = $data.DisplayName
        $UpnLbl.Text           = $data.UserPrincipalName
        $RefreshBtn.IsEnabled  = $true
        $OptimizeBtn.IsEnabled = $true
        $AddValueBox.IsEnabled = $true
        $AddAttrBtn.IsEnabled  = $true

        for ($i = 1; $i -le 15; $i++) {
            $val = $data."ExtensionAttribute$i"
            $script:attrValueBoxes[$i].Text = if ($null -eq $val) { '' } else { $val }
        }
        Set-Status "Loaded $($data.UserPrincipalName)" Green
    } catch {
        Set-Status "Error: $($_.Exception.Message)" Red
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Load Failed',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
}

function Find-MgUsers {
    [CmdletBinding()]
    param(
        [string]$Query,
        [switch]$All
    )

    Assert-MgGraphConnection
    $props = 'id,displayName,userPrincipalName,onPremisesExtensionAttributes'
    if ($Query -and $Query.Trim() -ne '') {
        $safeQuery = ConvertTo-ODataStringLiteral -Value $Query.Trim()
        $filter    = "startswith(displayName,'$safeQuery') or startswith(userPrincipalName,'$safeQuery')"
        try {
            $users = Get-MgUser -Filter $filter -Property $props -ConsistencyLevel 'eventual' -CountVariable 'userCount' -All
        } catch {
            $users = Get-MgUser -Property $props -All |
                Where-Object {
                    ($_.DisplayName -and $_.DisplayName -like "*$Query*") -or
                    ($_.UserPrincipalName -and $_.UserPrincipalName -like "*$Query*")
                }
        }
    }
    else {
        try {
            $users = Get-MgUser -Property $props -All
        } catch {
            $users = Get-MgUser -Property $props
        }
    }

    foreach ($user in $users) {
        [PSCustomObject]@{
            Id                = $user.Id
            UserPrincipalName = $user.UserPrincipalName
            DisplayName       = $user.DisplayName
            AttributeNumber   = $null
            Value             = $null
            OnPremisesExtensionAttributes = $user.OnPremisesExtensionAttributes
        }
    }
}

function Populate-Results {
    param([object[]]$Items)
    $ResultsGrid.ItemsSource = $null
    if (-not $Items -or $Items.Count -eq 0) { Set-Status 'No results found.' Orange; return }
    $list = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
    foreach ($r in $Items) {
        $list.Add([PSCustomObject]@{
            UPN         = $r.UserPrincipalName
            DisplayName = $r.DisplayName
            Slot        = if ($null -eq $r.AttributeNumber) { '' } else { "EA$($r.AttributeNumber)" }
            Value       = $r.Value
            Id          = $r.Id
        }) | Out-Null
    }
    $ResultsGrid.ItemsSource = $list
    Set-Status "$($Items.Count) result(s) found." Green
}

function New-ChildDialog {
    param([string]$XamlStr)
    $xd = [xml]$XamlStr
    $dr = New-Object System.Xml.XmlNodeReader $xd
    $dlg = [System.Windows.Markup.XamlReader]::Load($dr)
    $dlg.Owner = $window
    return $dlg
}

function Show-BulkAddDlg {
    param([string[]]$Ids)
    $x  = '<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" '
    $x += 'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
    $x += 'Title="Bulk Add" Width="390" Height="192" '
    $x += 'WindowStartupLocation="CenterOwner" ResizeMode="NoResize">'
    $x += '<StackPanel Margin="14">'
    $x += '<TextBlock x:Name="TitleLbl" Margin="0,0,0,10"/>'
    $x += '<Grid Margin="0,0,0,10"><Grid.ColumnDefinitions>'
    $x += '<ColumnDefinition Width="*"/><ColumnDefinition Width="12"/>'
    $x += '<ColumnDefinition Width="Auto"/><ColumnDefinition Width="72"/>'
    $x += '</Grid.ColumnDefinitions>'
    $x += '<TextBox x:Name="ValBox" Height="26" VerticalContentAlignment="Center" Padding="4,0"/>'
    $x += '<TextBlock Grid.Column="2" Text="Slot (opt):" VerticalAlignment="Center" Margin="0,0,6,0"/>'
    $x += '<ComboBox x:Name="SlotBox" Grid.Column="3" Height="26" VerticalContentAlignment="Center"/>'
    $x += '</Grid>'
    $x += '<StackPanel Orientation="Horizontal" HorizontalAlignment="Right">'
    $x += '<Button x:Name="OkBtn" Content="Add" Width="80" Height="26" Margin="0,0,8,0"/>'
    $x += '<Button x:Name="CancelBtn" Content="Cancel" Width="80" Height="26"/>'
    $x += '</StackPanel></StackPanel></Window>'

    $dlg = New-ChildDialog -XamlStr $x
    $dlg.FindName('TitleLbl').Text = "Add value to $($Ids.Count) selected user(s):"
    $sc = $dlg.FindName('SlotBox')
    $sc.Items.Add('Auto') | Out-Null
    1..15 | ForEach-Object { $sc.Items.Add("EA$_") | Out-Null }
    $sc.SelectedIndex = 0
    $vb = $dlg.FindName('ValBox')

    $dlg.FindName('CancelBtn').Add_Click({ $dlg.DialogResult = $false; $dlg.Close() }.GetNewClosure())
    $dlg.FindName('OkBtn').Add_Click({
        $v = $vb.Text.Trim()
        if ($v -eq '') { return }
        $dlg.Tag = [PSCustomObject]@{ Value = $v; SlotIndex = $sc.SelectedIndex }
        $dlg.DialogResult = $true; $dlg.Close()
    }.GetNewClosure())

    if ($dlg.ShowDialog()) {
        $info = $dlg.Tag
        try {
            $params = @{ UserIds = $Ids; Value = $info.Value }
            if ($info.SlotIndex -gt 0) { $params['AttributeNumber'] = $info.SlotIndex }
            $res = Add-M365ExtensionAttributeBulk @params
            $ok  = ($res | Where-Object  Success).Count
            $err = ($res | Where-Object { -not $_.Success }).Count
            Set-Status "Bulk Add: $ok succeeded, $err failed." (if ($err) {'Orange'} else {'Green'})
            if ($err) {
                $msg = ($res | Where-Object { -not $_.Success } |
                    ForEach-Object { "$($_.UserId): $($_.Error)" }) -join "`n"
                [System.Windows.MessageBox]::Show($msg, 'Bulk Add -- Errors',
                    [System.Windows.MessageBoxButton]::OK,
                    [System.Windows.MessageBoxImage]::Warning) | Out-Null
            }
        } catch { Set-Status "Bulk Add failed: $($_.Exception.Message)" Red }
    }
}

function Show-BulkRemoveDlg {
    param([string[]]$Ids)
    $x  = '<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" '
    $x += 'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
    $x += 'Title="Bulk Remove" Width="390" Height="218" '
    $x += 'WindowStartupLocation="CenterOwner" ResizeMode="NoResize">'
    $x += '<StackPanel Margin="14">'
    $x += '<TextBlock x:Name="TitleLbl" Margin="0,0,0,10"/>'
    $x += '<RadioButton x:Name="ByValRb" Content="By value:" IsChecked="True" Margin="0,0,0,4"/>'
    $x += '<TextBox x:Name="ValBox" Height="26" Margin="14,0,0,8" '
    $x += 'VerticalContentAlignment="Center" Padding="4,0"/>'
    $x += '<StackPanel Orientation="Horizontal" Margin="0,0,0,14">'
    $x += '<RadioButton x:Name="BySlotRb" Content="By slot:" VerticalAlignment="Center" Margin="0,0,8,0"/>'
    $x += '<ComboBox x:Name="SlotBox" Height="26" Width="72" VerticalContentAlignment="Center"/>'
    $x += '</StackPanel>'
    $x += '<StackPanel Orientation="Horizontal" HorizontalAlignment="Right">'
    $x += '<Button x:Name="OkBtn" Content="Remove" Width="80" Height="26" Margin="0,0,8,0"/>'
    $x += '<Button x:Name="CancelBtn" Content="Cancel" Width="80" Height="26"/>'
    $x += '</StackPanel></StackPanel></Window>'

    $dlg = New-ChildDialog -XamlStr $x
    $dlg.FindName('TitleLbl').Text = "Remove from $($Ids.Count) selected user(s):"
    $sc    = $dlg.FindName('SlotBox')
    $byVal = $dlg.FindName('ByValRb')
    $vb    = $dlg.FindName('ValBox')
    1..15 | ForEach-Object { $sc.Items.Add("EA$_") | Out-Null }
    $sc.SelectedIndex = 0

    $dlg.FindName('CancelBtn').Add_Click({ $dlg.DialogResult = $false; $dlg.Close() }.GetNewClosure())
    $dlg.FindName('OkBtn').Add_Click({
        $dlg.Tag = [PSCustomObject]@{
            ByValue   = [bool]$byVal.IsChecked
            Value     = $vb.Text.Trim()
            SlotIndex = $sc.SelectedIndex
        }
        $dlg.DialogResult = $true; $dlg.Close()
    }.GetNewClosure())

    if ($dlg.ShowDialog()) {
        $info = $dlg.Tag
        try {
            if ($info.ByValue) {
                if ($info.Value -eq '') { return }
                $res = Remove-M365ExtensionAttributeBulk -UserIds $Ids -Value $info.Value
            } else {
                $res = Remove-M365ExtensionAttributeBulk -UserIds $Ids -AttributeNumber ($info.SlotIndex + 1)
            }
            $ok  = ($res | Where-Object  Success).Count
            $err = ($res | Where-Object { -not $_.Success }).Count
            Set-Status "Bulk Remove: $ok succeeded, $err failed." (if ($err) {'Orange'} else {'Green'})
            if ($err) {
                $msg = ($res | Where-Object { -not $_.Success } |
                    ForEach-Object { "$($_.UserId): $($_.Error)" }) -join "`n"
                [System.Windows.MessageBox]::Show($msg, 'Bulk Remove -- Errors',
                    [System.Windows.MessageBoxButton]::OK,
                    [System.Windows.MessageBoxImage]::Warning) | Out-Null
            }
        } catch { Set-Status "Bulk Remove failed: $($_.Exception.Message)" Red }
    }
}

function Show-BulkSetDlg {
    param([string[]]$Ids)
    $x  = '<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" '
    $x += 'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
    $x += 'Title="Bulk Set" Width="390" Height="210" '
    $x += 'WindowStartupLocation="CenterOwner" ResizeMode="NoResize">'
    $x += '<StackPanel Margin="14">'
    $x += '<TextBlock x:Name="TitleLbl" Margin="0,0,0,10"/>'
    $x += '<Grid Margin="0,0,0,8"><Grid.ColumnDefinitions>'
    $x += '<ColumnDefinition Width="60"/><ColumnDefinition Width="72"/>'
    $x += '<ColumnDefinition Width="12"/><ColumnDefinition Width="*"/>'
    $x += '</Grid.ColumnDefinitions>'
    $x += '<TextBlock Grid.Column="0" Text="Slot:" VerticalAlignment="Center"/>'
    $x += '<ComboBox x:Name="SlotBox" Grid.Column="1" Height="26" VerticalContentAlignment="Center"/>'
    $x += '<TextBlock Grid.Column="2" Text="" />'
    $x += '<CheckBox x:Name="OverwriteCb" Grid.Column="3" Content="Allow overwrite" VerticalAlignment="Center" IsChecked="True"/>'
    $x += '</Grid>'
    $x += '<Grid Margin="0,0,0,12"><Grid.ColumnDefinitions>'
    $x += '<ColumnDefinition Width="60"/><ColumnDefinition Width="*"/>'
    $x += '</Grid.ColumnDefinitions>'
    $x += '<TextBlock Grid.Column="0" Text="Value:" VerticalAlignment="Center"/>'
    $x += '<TextBox x:Name="ValBox" Grid.Column="1" Height="26" VerticalContentAlignment="Center" Padding="4,0"/>'
    $x += '</Grid>'
    $x += '<StackPanel Orientation="Horizontal" HorizontalAlignment="Right">'
    $x += '<Button x:Name="OkBtn" Content="Set" Width="80" Height="26" Margin="0,0,8,0"/>'
    $x += '<Button x:Name="CancelBtn" Content="Cancel" Width="80" Height="26"/>'
    $x += '</StackPanel></StackPanel></Window>'

    $dlg = New-ChildDialog -XamlStr $x
    $dlg.FindName('TitleLbl').Text = "Set extension attribute on $($Ids.Count) selected user(s):"
    $sc  = $dlg.FindName('SlotBox')
    $vb  = $dlg.FindName('ValBox')
    $ocb = $dlg.FindName('OverwriteCb')
    1..15 | ForEach-Object { $sc.Items.Add("EA$_") | Out-Null }
    $sc.SelectedIndex = 0

    $dlg.FindName('CancelBtn').Add_Click({ $dlg.DialogResult = $false; $dlg.Close() }.GetNewClosure())
    $dlg.FindName('OkBtn').Add_Click({
        $v = $vb.Text.Trim()
        if ($v -eq '') {
            [System.Windows.MessageBox]::Show('Enter a value to set.', 'Bulk Set',
                [System.Windows.MessageBoxButton]::OK,
                [System.Windows.MessageBoxImage]::Information) | Out-Null
            return
        }
        $dlg.Tag = [PSCustomObject]@{
            SlotNumber     = $sc.SelectedIndex + 1
            Value          = $v
            AllowOverwrite = [bool]$ocb.IsChecked
        }
        $dlg.DialogResult = $true; $dlg.Close()
    }.GetNewClosure())

    if ($dlg.ShowDialog()) {
        $info = $dlg.Tag
        try {
            $res = Set-M365ExtensionAttributeBulk -UserIds $Ids `
                -AttributeNumber $info.SlotNumber -Value $info.Value `
                -AllowOverwrite:$info.AllowOverwrite
            $ok  = ($res | Where-Object  Success).Count
            $err = ($res | Where-Object { -not $_.Success }).Count
            Set-Status "Bulk Set: $ok succeeded, $err failed." (if ($err) {'Orange'} else {'Green'})
            if ($err) {
                $msg = ($res | Where-Object { -not $_.Success } |
                    ForEach-Object { "$($_.UserId): $($_.Error)" }) -join "`n"
                [System.Windows.MessageBox]::Show($msg, 'Bulk Set -- Errors',
                    [System.Windows.MessageBoxButton]::OK,
                    [System.Windows.MessageBoxImage]::Warning) | Out-Null
            }
        } catch { Set-Status "Bulk Set failed: $($_.Exception.Message)" Red }
    }
}

#endregion

#region === PLACEHOLDER HINTS ===

function Wire-Hint {
    param($box, $hint)
    $hint.Visibility = if ($box.Text -eq '') {
        [System.Windows.Visibility]::Visible
    } else {
        [System.Windows.Visibility]::Collapsed
    }
    # GetNewClosure() captures $box and $hint by value so they survive after the function returns
    $box.Add_TextChanged({
        $hint.Visibility = if ($box.Text -eq '') {
            [System.Windows.Visibility]::Visible
        } else {
            [System.Windows.Visibility]::Collapsed
        }
    }.GetNewClosure())
}

Wire-Hint $SearchValueBox $SearchValueHint
Wire-Hint $UserLookupBox  $UserLookupHint
Wire-Hint $AddValueBox    $AddValueHint

#endregion

#region === EVENTS ===

$ConnectBtn.Add_Click({
    try {
        Set-Status 'Connecting to Microsoft Graph...'
        Connect-MgGraph -Scopes 'User.ReadWrite.All' -NoWelcome
        Update-ConnUI
    } catch { Set-Status "Connection failed: $($_.Exception.Message)" Red }
})

$SearchBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    $val = $SearchValueBox.Text.Trim()
    if ($val -eq '') {
        [System.Windows.MessageBox]::Show('Enter a search value.', 'Search',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    try {
        Set-Status 'Searching...'
        $params = @{ Value = $val; All = $true }
        if ($SlotCombo.SelectedIndex -gt 0) { $params['AttributeNumber'] = $SlotCombo.SelectedIndex }
        Populate-Results -Items @(Find-M365UsersWithExtensionAttribute @params)
    } catch { Set-Status "Search failed: $($_.Exception.Message)" Red }
})

$SearchValueBox.Add_KeyDown({
    param($s, $e)
    if ($e.Key -eq [System.Windows.Input.Key]::Return) {
        $SearchBtn.RaiseEvent((New-Object System.Windows.RoutedEventArgs(
            [System.Windows.Controls.Button]::ClickEvent)))
    }
})

$SearchUsersBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    $query = $UserSearchBox.Text.Trim()
    try {
        Set-Status 'Searching users...'
        Populate-Results -Items @(Find-MgUsers -Query $query -All)
    } catch {
        Set-Status "Search users failed: $($_.Exception.Message)" Red
    }
})

$GetAllUsersBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    try {
        Set-Status 'Loading all users...'
        Populate-Results -Items @(Find-MgUsers -All)
    } catch {
        Set-Status "Load all users failed: $($_.Exception.Message)" Red
    }
})

$GetAttrBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    if ($ResultsGrid.SelectedItems.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Select one or more users from the results list first.', 'Get Attribute',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    if ($UserAttrSlotCombo.SelectedIndex -le 0) {
        [System.Windows.MessageBox]::Show('Select an extension attribute slot first.', 'Get Attribute',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    $slot = $UserAttrSlotCombo.SelectedIndex
    $items = @()
    try {
        foreach ($row in $ResultsGrid.SelectedItems) {
            $userData = Get-M365ExtensionAttributes -UserId $row.Id
            $items += [PSCustomObject]@{
                Id                = $userData.Id
                UserPrincipalName = $userData.UserPrincipalName
                DisplayName       = $userData.DisplayName
                AttributeNumber   = $slot
                Value             = $userData."ExtensionAttribute$slot"
            }
        }
        Populate-Results -Items $items
    } catch {
        Set-Status "Get attribute failed: $($_.Exception.Message)" Red
    }
})

$GetUserBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    $uid = $UserLookupBox.Text.Trim()
    if ($uid -eq '') {
        [System.Windows.MessageBox]::Show('Enter a UPN or Object ID.', 'Get User',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    Load-UserAttrs -UserId $uid
})

$LoadPastedBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    $lines = $PasteListBox.Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }
    if (-not $lines -or $lines.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Paste one or more UPNs or object IDs first.', 'Load Users',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }

    $items = @()
    try {
        foreach ($id in $lines) {
            try {
                $user = Get-MgUser -UserId $id -Property 'id,displayName,userPrincipalName,onPremisesExtensionAttributes'
                $items += [PSCustomObject]@{
                    Id                = $user.Id
                    UserPrincipalName = $user.UserPrincipalName
                    DisplayName       = $user.DisplayName
                    AttributeNumber   = $null
                    Value             = $null
                }
            } catch {
                $items += [PSCustomObject]@{
                    Id                = $id
                    UserPrincipalName = $id
                    DisplayName       = '<Not found>'
                    AttributeNumber   = $null
                    Value             = '<Load failed>'
                }
            }
        }
        Populate-Results -Items $items
    } catch {
        Set-Status "Load pasted users failed: $($_.Exception.Message)" Red
    }
})

$UserLookupBox.Add_KeyDown({
    param($s, $e)
    if ($e.Key -eq [System.Windows.Input.Key]::Return) {
        $GetUserBtn.RaiseEvent((New-Object System.Windows.RoutedEventArgs(
            [System.Windows.Controls.Button]::ClickEvent)))
    }
})

$UserSearchBox.Add_KeyDown({
    param($s, $e)
    if ($e.Key -eq [System.Windows.Input.Key]::Return) {
        $SearchUsersBtn.RaiseEvent((New-Object System.Windows.RoutedEventArgs(
            [System.Windows.Controls.Button]::ClickEvent)))
    }
})

$ClearBtn.Add_Click({
    $SearchValueBox.Clear()
    $UserLookupBox.Clear()
    $UserSearchBox.Clear()
    $PasteListBox.Clear()
    $SlotCombo.SelectedIndex = 0
    $UserAttrSlotCombo.SelectedIndex = 0
    $ResultsGrid.ItemsSource = $null
    $SelCountLbl.Text = '0 selected'
    Set-Status 'Ready'
})

$ResultsGrid.Add_SelectionChanged({
    $SelCountLbl.Text = "$($ResultsGrid.SelectedItems.Count) selected"
})

$ResultsGrid.Add_MouseDoubleClick({
    $item = $ResultsGrid.SelectedItem
    if ($item -and $item.Id) { Load-UserAttrs -UserId $item.Id }
})

$RefreshBtn.Add_Click({
    if ($script:currentUserId) { Load-UserAttrs -UserId $script:currentUserId }
})

$OptimizeBtn.Add_Click({
    if (-not $script:currentUserId) { return }
    $r = [System.Windows.MessageBox]::Show(
        "Optimize extension attributes for $($script:currentUserUpn)?`n`nThis will remove duplicates, sort, and compact all 15 slots.",
        'Optimize', [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Question)
    if ($r -ne [System.Windows.MessageBoxResult]::Yes) { return }
    try {
        $result = Optimize-M365ExtensionAttributes -UserId $script:currentUserId
        Set-Status (if ($result.Changed) {
            "Optimized -- $($result.DuplicatesRemoved) duplicate(s) removed."
        } else { 'No changes needed; attributes are already optimal.' }) Green
        Load-UserAttrs -UserId $script:currentUserId
    } catch { Set-Status "Optimize failed: $($_.Exception.Message)" Red }
})

$AddAttrBtn.Add_Click({
    $val = $AddValueBox.Text.Trim()
    if ($val -eq '') { Set-Status 'Enter a value to add.' Orange; return }
    try {
        Add-M365ExtensionAttribute -UserId $script:currentUserId -Value $val | Out-Null
        Set-Status "Added '$val'." Green
        $AddValueBox.Clear()
        Load-UserAttrs -UserId $script:currentUserId
    } catch { Set-Status "Add failed: $($_.Exception.Message)" Red }
})

$AddValueBox.Add_KeyDown({
    param($s, $e)
    if ($e.Key -eq [System.Windows.Input.Key]::Return -and $AddAttrBtn.IsEnabled) {
        $AddAttrBtn.RaiseEvent((New-Object System.Windows.RoutedEventArgs(
            [System.Windows.Controls.Button]::ClickEvent)))
    }
})

$BulkAddBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    if ($ResultsGrid.SelectedItems.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Select users from the results list first.', 'Bulk Add',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    Show-BulkAddDlg -Ids @($ResultsGrid.SelectedItems | ForEach-Object { $_.Id })
})

$BulkSetBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    if ($ResultsGrid.SelectedItems.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Select users from the results list first.', 'Bulk Set',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    Show-BulkSetDlg -Ids @($ResultsGrid.SelectedItems | ForEach-Object { $_.Id })
})

$BulkRemoveBtn.Add_Click({
    if (-not (Assert-Conn)) { return }
    if ($ResultsGrid.SelectedItems.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Select users from the results list first.', 'Bulk Remove',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    Show-BulkRemoveDlg -Ids @($ResultsGrid.SelectedItems | ForEach-Object { $_.Id })
})

#endregion

#region === INIT AND SHOW ===

Update-ConnUI
$window.ShowDialog() | Out-Null

#endregion
