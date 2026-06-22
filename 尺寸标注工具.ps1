Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, Microsoft.VisualBasic

# ====== 公差数据表 ======
$script:it14Table = @(
    @{Max=3;IT=250}, @{Max=6;IT=300}, @{Max=10;IT=360},
    @{Max=18;IT=430}, @{Max=30;IT=520}, @{Max=50;IT=620},
    @{Max=80;IT=740}, @{Max=120;IT=870}, @{Max=180;IT=1000},
    @{Max=250;IT=1150}, @{Max=315;IT=1300}, @{Max=400;IT=1400},
    @{Max=500;IT=1550}, @{Max=630;IT=1750}, @{Max=800;IT=2000},
    @{Max=1000;IT=2300}, @{Max=1250;IT=2600}, @{Max=1600;IT=3100},
    @{Max=2000;IT=3700}, @{Max=2500;IT=4400}, @{Max=3150;IT=5400}
)

$script:angleTable = @(
    @{Max=10;Tol="1°30''"},
    @{Max=50;Tol="1°"},
    @{Max=120;Tol="0°30''"},
    @{Max=400;Tol="0°15''"},
    @{Max=1e9;Tol="0°10''"}
)

function Get-IT14Half($sizeMM) {
    $s = [double]$sizeMM
    foreach ($row in $script:it14Table) {
        if ($s -le $row.Max) { return [math]::Round($row.IT / 2.0, 0) / 1000.0 }
    }
    $last = $script:it14Table[-1]
    return [math]::Round($last.IT / 2.0, 0) / 1000.0
}

function Get-AngleTol($sideMM) {
    $s = [double]$sideMM
    foreach ($row in $script:angleTable) {
        if ($s -le $row.Max) { return $row.Tol }
    }
    return $script:angleTable[-1].Tol
}

# ====== 状态变量 ======
$script:selectedPrefix = "Φ"
$script:upperSign = "+"
$script:lowerSign = "−"
$script:tolMode = "UpDown"
$script:configPath = Join-Path $PSScriptRoot "尺寸标注工具_config.json"

# 加载自定义前缀
$script:customPrefixes = @()
$script:prefixesDirty = $false
if (Test-Path $script:configPath) {
    try {
        $loaded = Get-Content $script:configPath -Raw | ConvertFrom-Json -ErrorAction Stop
        if ($null -eq $loaded) {
            $script:customPrefixes = @()
        } elseif ($loaded -is [array]) {
            $script:customPrefixes = @($loaded | ForEach-Object { $_.ToString() })
        } else {
            $script:customPrefixes = @($loaded.ToString())
        }
    } catch {
        $script:customPrefixes = @()
    }
}

function Show-PrefixInputBox {
    param(
        [string]$Prompt,
        [string]$Title,
        [string]$Default = ""
    )
    $win = $script:mainWindow
    if ($win) { $win.Topmost = $false }
    try {
        return [Microsoft.VisualBasic.Interaction]::InputBox($Prompt, $Title, $Default)
    } finally {
        if ($win) {
            $win.Topmost = $true
            $win.Activate() | Out-Null
        }
    }
}

# ====== UI XAML ======
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        Title="尺寸标注快捷输入" Width="440" Height="700"
        WindowStyle="SingleBorderWindow" ResizeMode="CanMinimize"
        ShowInTaskbar="True"
        Background="#1a1d23" Foreground="#e1e2e4"
        FontFamily="Microsoft YaHei" Topmost="True">
  <ScrollViewer VerticalScrollBarVisibility="Auto">
  <Grid Margin="18,14,18,14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <TextBlock Grid.Row="0" Text="尺寸标注快捷输入" FontSize="18" FontWeight="SemiBold"
               Foreground="#f0f1f2" Margin="0,0,0,2"/>
    <TextBlock Grid.Row="1" Text="选中 Excel 单元格后，在此输入标注"
               FontSize="12" Foreground="#7e818a" Margin="0,0,0,12"/>

    <StackPanel Grid.Row="2">
      <!-- 前缀符号 -->
      <Grid Margin="0,0,0,6">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock Text="前缀符号" FontSize="11" Foreground="#8b8f98" VerticalAlignment="Center"/>
        <Button Grid.Column="1" Name="BtnSavePrefixes" Content="保存前缀" Height="26" MinWidth="72"
                FontSize="11" Padding="8,2"
                Background="#2a2d35" Foreground="#c0c4ce"
                BorderBrush="#353840" BorderThickness="1" Cursor="Hand"
                ToolTip="保存当前自定义前缀到本地，关闭程序前请先点击确认"/>
      </Grid>
      <WrapPanel Name="PrefixPanel" Margin="0,0,0,4"/>
      <TextBlock Name="PrefixSaveStatus" Text="" FontSize="11" Foreground="#7e818a" Margin="0,0,0,8"/>

      <!-- 公称数值 -->
      <TextBlock Text="数值" FontSize="13" Foreground="#a0a4ae" Margin="0,0,0,4"/>
      <TextBox Name="MainValue" Height="44" FontSize="22"
               Background="#2a2d35" Foreground="#f0f1f2"
               BorderBrush="#353840" BorderThickness="1"
               CaretBrush="#5b7fcc" Padding="10,6" Margin="0,0,0,12"/>

      <!-- 模式选择：两行 -->
      <TextBlock Text="公差模式" FontSize="11" Foreground="#8b8f98" Margin="0,0,0,6"/>
      <StackPanel Name="ModeRow1" Orientation="Horizontal" Margin="0,0,0,6"/>
      <StackPanel Name="ModeRow2" Orientation="Horizontal" Margin="0,0,0,12"/>

      <!-- 上下标公差 -->
      <Grid Name="PanelUpDown">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Grid.Row="0" Text="上公差（上标）" FontSize="11" Foreground="#8b8f98" Margin="0,4,0,4"/>
        <Grid Grid.Row="1" Margin="0,0,0,8">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
          </Grid.ColumnDefinitions>
          <StackPanel Name="UpperSignPanel" Orientation="Horizontal" Margin="0,0,6,0"/>
          <TextBox Grid.Column="1" Name="UpperVal" Height="32" FontSize="15"
                   Background="#2a2d35" Foreground="#f0f1f2"
                   BorderBrush="#353840" CaretBrush="#5b7fcc" Padding="8,4"/>
        </Grid>

        <TextBlock Grid.Row="2" Text="下公差（下标）" FontSize="11" Foreground="#8b8f98" Margin="0,2,0,4"/>
        <Grid Grid.Row="3">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
          </Grid.ColumnDefinitions>
          <StackPanel Name="LowerSignPanel" Orientation="Horizontal" Margin="0,0,6,0"/>
          <TextBox Grid.Column="1" Name="LowerVal" Height="32" FontSize="15"
                   Background="#2a2d35" Foreground="#f0f1f2"
                   BorderBrush="#353840" CaretBrush="#5b7fcc" Padding="8,4"/>
        </Grid>
      </Grid>

      <!-- ± 输入 -->
      <Grid Name="PanelSym" Visibility="Collapsed">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="34"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <TextBlock Text="±" FontSize="18" Foreground="#d0c87a" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        <TextBox Grid.Column="1" Name="SymVal" Height="32" FontSize="15"
                 Background="#2a2d35" Foreground="#f0f1f2"
                 BorderBrush="#353840" CaretBrush="#5b7fcc" Padding="8,4"/>
      </Grid>

      <!-- IT14 查询 -->
      <Grid Name="PanelIT14" Visibility="Collapsed">
        <TextBlock Text="GB/T 1800.1-2009  IT14级  ±1/2△"
                   FontSize="11" Foreground="#7e818a" Margin="0,0,0,6"/>
        <TextBlock Name="IT14Result" Text="——" FontSize="20"
                   Foreground="#6bdb8c" FontWeight="SemiBold" Margin="0,4,0,0"/>
      </Grid>

      <!-- 角度公差 -->
      <Grid Name="PanelAngle" Visibility="Collapsed">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0" Orientation="Horizontal">
          <TextBlock Text="短边长度" FontSize="13" Foreground="#a0a4ae" VerticalAlignment="Center" Margin="0,0,6,0"/>
          <TextBox Name="AngleSide" Width="80" Height="32" FontSize="15"
                   Background="#2a2d35" Foreground="#f0f1f2"
                   BorderBrush="#353840" CaretBrush="#5b7fcc" Padding="6,4"/>
          <TextBlock Text="mm" FontSize="13" Foreground="#a0a4ae" VerticalAlignment="Center" Margin="4,0,0,0"/>
        </StackPanel>
        <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,6,0,0">
          <TextBlock Text="GB/T 1804-2000  C级  →  " FontSize="11" Foreground="#7e818a" VerticalAlignment="Center"/>
          <TextBlock Name="AngleResult" Text="——" FontSize="18" Foreground="#6bdb8c" FontWeight="SemiBold"/>
        </StackPanel>
      </Grid>

      <!-- 形位公差 -->
      <Grid Name="PanelGDT" Visibility="Collapsed">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" Text="基准 / 后缀" FontSize="11" Foreground="#8b8f98" Margin="0,0,0,4"/>
        <TextBox Grid.Row="1" Name="SuffixVal" Height="32" FontSize="15"
                 Background="#2a2d35" Foreground="#f0f1f2"
                 BorderBrush="#353840" CaretBrush="#5b7fcc" Padding="8,4"/>
      </Grid>

      <!-- 预览 -->
      <Border Background="#181a1f" CornerRadius="6" Padding="14" Height="52" Margin="0,12,0,14">
        <TextBlock Name="PreviewText" Text="输入数值后在此预览" FontSize="22"
                   Foreground="#555860" HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>

      <!-- 操作按钮 -->
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="60"/>
        </Grid.ColumnDefinitions>
        <Button Name="BtnWrite" Content="写入 Excel" Height="42"
                Background="#3971db" Foreground="White" FontSize="14" FontWeight="Medium"
                BorderThickness="0" Margin="0,0,4,0"/>
        <Button Grid.Column="1" Name="BtnCopy" Content="复制文本" Height="42"
                Background="#2a2d35" Foreground="#c0c4ce" FontSize="14"
                BorderBrush="#353840" BorderThickness="1" Margin="2,0,2,0"/>
        <Button Grid.Column="2" Name="BtnClear" Content="清空" Height="42"
                Background="Transparent" Foreground="#7e818a" FontSize="12"
                BorderBrush="#2e3138" BorderThickness="1" Margin="4,0,0,0"/>
      </Grid>

      <TextBlock Name="StatusText" Text="" FontSize="12"
                 HorizontalAlignment="Center" Margin="0,10,0,0" Foreground="#7e818a"/>
    </StackPanel>
  </Grid>
  </ScrollViewer>
</Window>
"@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)
$script:mainWindow = $window

# ====== 控件绑定 ======
$MainValue      = $window.FindName("MainValue")
$UpperVal       = $window.FindName("UpperVal")
$LowerVal       = $window.FindName("LowerVal")
$SymVal         = $window.FindName("SymVal")
$SuffixVal      = $window.FindName("SuffixVal")
$UpperSignPanel = $window.FindName("UpperSignPanel")
$LowerSignPanel = $window.FindName("LowerSignPanel")
$PreviewText    = $window.FindName("PreviewText")
$StatusText     = $window.FindName("StatusText")
$PrefixPanel    = $window.FindName("PrefixPanel")
$BtnSavePrefixes = $window.FindName("BtnSavePrefixes")
$PrefixSaveStatus = $window.FindName("PrefixSaveStatus")
$BtnWrite       = $window.FindName("BtnWrite")
$BtnCopy        = $window.FindName("BtnCopy")
$BtnClear       = $window.FindName("BtnClear")
$PanelUpDown    = $window.FindName("PanelUpDown")
$PanelSym       = $window.FindName("PanelSym")
$PanelIT14      = $window.FindName("PanelIT14")
$PanelAngle     = $window.FindName("PanelAngle")
$PanelGDT       = $window.FindName("PanelGDT")
$IT14Result     = $window.FindName("IT14Result")
$AngleSide      = $window.FindName("AngleSide")
$AngleResult    = $window.FindName("AngleResult")
$ModeRow1       = $window.FindName("ModeRow1")
$ModeRow2       = $window.FindName("ModeRow2")

# ====== 公共工具函数 ======
function Highlight-OneInPanel($panel, $activeBtn) {
    foreach ($child in $panel.Children) {
        $child.Background = "#2a2d35"
        $child.BorderBrush = "#353840"
    }
    $activeBtn.Background = "#3b4b6b"
    $activeBtn.BorderBrush = "#5b7fcc"
}

function Set-ModePanelVisibility($mode) {
    $PanelUpDown.Visibility = if ($mode -eq "UpDown") { "Visible" } else { "Collapsed" }
    $PanelSym.Visibility    = if ($mode -eq "Sym")    { "Visible" } else { "Collapsed" }
    $PanelIT14.Visibility   = if ($mode -eq "IT14")   { "Visible" } else { "Collapsed" }
    $PanelAngle.Visibility  = if ($mode -eq "Angle")  { "Visible" } else { "Collapsed" }
    $PanelGDT.Visibility    = if ($mode -eq "GDT")    { "Visible" } else { "Collapsed" }
}

function Style-ModeButtons($tag) {
    $allButtons = @()
    $ModeRow1.Children | ForEach-Object { $allButtons += $_ }
    $ModeRow2.Children | ForEach-Object { $allButtons += $_ }
    foreach ($btn in $allButtons) {
        if ($btn.Tag -eq $tag) {
            $btn.Background = "#3b4b6b"
            $btn.BorderBrush = "#5b7fcc"
            $btn.Foreground = "#d0dbff"
        } else {
            $btn.Background = "#2a2d35"
            $btn.BorderBrush = "#353840"
            $btn.Foreground = "#7e818a"
        }
    }
}

function Get-CustomPrefixesJson {
    param([string[]]$Items)
    if ($Items.Count -eq 0) { return "[]" }
    if ($Items.Count -eq 1) {
        return "[" + (ConvertTo-Json -InputObject $Items[0] -Compress) + "]"
    }
    return (ConvertTo-Json -InputObject $Items -Compress)
}

function Sync-CustomPrefixesFromUI {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($child in $PrefixPanel.Children) {
        if ($child.Tag -eq "CustomPrefix") {
            $sym = $child.Content.ToString().Trim()
            if ($sym -and -not $list.Contains($sym)) {
                [void]$list.Add($sym)
            }
        }
    }
    $script:customPrefixes = @($list)
}

function Update-SavePrefixesButton {
    if ($null -eq $BtnSavePrefixes) { return }
    if ($script:prefixesDirty) {
        $BtnSavePrefixes.Content = "保存前缀 *"
        $BtnSavePrefixes.Foreground = "#ffd080"
        $BtnSavePrefixes.BorderBrush = "#8a6a30"
    } else {
        $BtnSavePrefixes.Content = "保存前缀"
        $BtnSavePrefixes.Foreground = "#c0c4ce"
        $BtnSavePrefixes.BorderBrush = "#353840"
    }
}

function Mark-PrefixesDirty {
    $script:prefixesDirty = $true
    Update-SavePrefixesButton
    if ($PrefixSaveStatus) {
        $PrefixSaveStatus.Text = "有未保存的自定义前缀，请点击「保存前缀」"
        $PrefixSaveStatus.Foreground = "#ffd080"
    }
}

function Save-CustomPrefixes {
    Sync-CustomPrefixesFromUI
    try {
        $dir = Split-Path $script:configPath -Parent
        if ($dir -and -not (Test-Path $dir)) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
        }
        $json = Get-CustomPrefixesJson $script:customPrefixes
        $tmpPath = "$script:configPath.tmp"
        [System.IO.File]::WriteAllText($tmpPath, $json, [System.Text.UTF8Encoding]::new($false))
        Move-Item -Path $tmpPath -Destination $script:configPath -Force

        $verifyRaw = [System.IO.File]::ReadAllText($script:configPath)
        if ($verifyRaw -ne $json) {
            throw "写入校验失败"
        }

        $script:prefixesDirty = $false
        Update-SavePrefixesButton

        if ($script:customPrefixes.Count -gt 0) {
            $names = $script:customPrefixes -join "、"
            $msg = "已保存 $($script:customPrefixes.Count) 个自定义前缀：$names"
        } else {
            $msg = "已保存（当前无自定义前缀）"
        }
        if ($PrefixSaveStatus) {
            $PrefixSaveStatus.Text = $msg
            $PrefixSaveStatus.Foreground = "#6bdb8c"
        }
        return $true
    } catch {
        if ($PrefixSaveStatus) {
            $PrefixSaveStatus.Text = "保存失败：$($_.Exception.Message)"
            $PrefixSaveStatus.Foreground = "#e07070"
        }
        return $false
    }
}

function Add-PrefixContextMenu($btn, $sym) {
    $menu = New-Object System.Windows.Controls.ContextMenu

    $editItem = New-Object System.Windows.Controls.MenuItem
    $editItem.Header = "修改"
    $editItem.Tag = $btn
    $editItem.Add_Click({
        param($sender, $e)
        $targetBtn = [System.Windows.Controls.Button]$sender.Tag
        if ($null -eq $targetBtn) { return }
        $oldSym = $targetBtn.Content.ToString()
        $newSym = Show-PrefixInputBox "修改前缀符号" "修改" $oldSym
        if ([string]::IsNullOrWhiteSpace($newSym)) { return }
        $newSym = $newSym.Trim()
        if ($newSym -eq $oldSym) { return }
        $dup = $PrefixPanel.Children | Where-Object {
            $_ -ne $targetBtn -and ($_.ToolTip.ToString() -eq $newSym -or $_.Content.ToString() -eq $newSym)
        }
        if ($dup) {
            [System.Windows.MessageBox]::Show("该前缀已存在", "提示", "OK", "Warning") | Out-Null
            return
        }
        $idx = [array]::IndexOf([string[]]$script:customPrefixes, $oldSym)
        if ($idx -ge 0) { $script:customPrefixes[$idx] = $newSym }
        $targetBtn.Content = $newSym
        $targetBtn.ToolTip = $newSym
        if ($script:selectedPrefix -eq $oldSym) {
            $script:selectedPrefix = $newSym
            Update-PrefixHighlight $newSym
            Update-Preview
        }
        Mark-PrefixesDirty
    })
    $menu.Items.Add($editItem) | Out-Null

    $delItem = New-Object System.Windows.Controls.MenuItem
    $delItem.Header = "删除"
    $delItem.Tag = $btn
    $delItem.Add_Click({
        param($sender, $e)
        $targetBtn = [System.Windows.Controls.Button]$sender.Tag
        if ($null -eq $targetBtn) { return }
        $symToRemove = $targetBtn.Content.ToString()
        $PrefixPanel.Children.Remove($targetBtn)
        $script:customPrefixes = @($script:customPrefixes | Where-Object { $_ -ne $symToRemove })
        Mark-PrefixesDirty
        if ($script:selectedPrefix -eq $symToRemove) {
            $script:selectedPrefix = "Φ"
            Update-PrefixHighlight "Φ"
            Update-Preview
        }
    })
    $menu.Items.Add($delItem) | Out-Null

    $btn.ContextMenu = $menu
}

function New-CustomPrefixButton($sym) {
    $nb = New-Object System.Windows.Controls.Button
    $nb.Tag = "CustomPrefix"
    $nb.Content = $sym
    $nb.ToolTip = $sym
    $nb.Width = 44
    $nb.Height = 34
    $nb.FontSize = 15
    $nb.FontWeight = "Medium"
    $nb.Margin = New-Object System.Windows.Thickness(0, 0, 5, 0)
    $nb.BorderThickness = New-Object System.Windows.Thickness(1)
    $nb.Cursor = "Hand"
    $nb.Background = "#2a2d35"
    $nb.BorderBrush = "#353840"
    $nb.Foreground = "#d0d3da"
    $nb.Add_Click({
        $raw = $this.ToolTip.ToString()
        if ($GDTSymbols -contains $raw) {
            $script:selectedPrefix = "$raw|Φ"
        } else {
            $script:selectedPrefix = $raw
        }
        Update-PrefixHighlight $raw
        Update-Preview
    })
    Add-PrefixContextMenu $nb $sym
    return $nb
}

function Update-PrefixHighlight($targetToolTip) {
    foreach ($child in $PrefixPanel.Children) {
        $child.Background = "#2a2d35"
        $child.BorderBrush = "#353840"
        $child.Foreground = "#d0d3da"
    }
    $found = $PrefixPanel.Children | Where-Object { $_.ToolTip -eq $targetToolTip }
    if ($found) {
        $found.Background = "#3b4b6b"
        $found.BorderBrush = "#5b7fcc"
        $found.Foreground = "#e8edff"
    }
}

# ====== 前缀符号按钮 ======
$prefixDefs = @("无","Φ","M","□","R","SR","C","SΦ","//","⟂","⌭","◎","⌖","∠")
$GDTSymbols = @("//","⟂","⌭","◎","⌖","∠")

foreach ($sym in $prefixDefs) {
    $display = if ($sym -eq "") { "无" } else { $sym }
    $btn = New-Object System.Windows.Controls.Button
    $btn.Content = $display
    $btn.ToolTip = $sym
    $btn.Width = 44
    $btn.Height = 34
    $btn.FontSize = if ($sym -eq "") { 11 } else { 15 }
    $btn.FontWeight = "Medium"
    $btn.Margin = New-Object System.Windows.Thickness(0, 0, 5, 0)
    $btn.BorderThickness = New-Object System.Windows.Thickness(1)
    $btn.Cursor = "Hand"

    $isActive = ($sym -eq "Φ")
    if ($isActive) {
        $btn.Background = "#3b4b6b"
        $btn.BorderBrush = "#5b7fcc"
        $btn.Foreground = "#e8edff"
    } else {
        $btn.Background = "#2a2d35"
        $btn.BorderBrush = "#353840"
        $btn.Foreground = "#d0d3da"
    }

    $btn.Add_Click({
        $raw = $this.ToolTip.ToString()
        if ($raw -eq "") {
            $script:selectedPrefix = ""
        } elseif ($GDTSymbols -contains $raw) {
            $script:selectedPrefix = "$raw|Φ"
        } else {
            $script:selectedPrefix = $raw
        }
        Update-PrefixHighlight $raw
        Update-Preview
    })
    $PrefixPanel.Children.Add($btn) | Out-Null
}

# 自定义前缀符号按钮
$btnCustom = New-Object System.Windows.Controls.Button
$btnCustom.Content = "+"
$btnCustom.ToolTip = "自定义符号"
$btnCustom.Width = 36
$btnCustom.Height = 34
$btnCustom.FontSize = 14
$btnCustom.Background = "#2a2d35"
$btnCustom.BorderBrush = "#353840"
$btnCustom.Foreground = "#7e818a"
$btnCustom.BorderThickness = New-Object System.Windows.Thickness(1)
$btnCustom.Cursor = "Hand"
$btnCustom.Add_Click({
    $sym = Show-PrefixInputBox "输入自定义前缀符号" "自定义" ""
    if ([string]::IsNullOrWhiteSpace($sym)) { return }
    $sym = $sym.Trim()
    $exists = $PrefixPanel.Children | Where-Object {
        $_.ToolTip.ToString() -eq $sym -or $_.Content.ToString() -eq $sym
    }
    if ($exists) {
        $exists.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
        return
    }
    if ($script:customPrefixes -notcontains $sym) {
        $script:customPrefixes += $sym
    }
    $nb = New-CustomPrefixButton $sym
    $PrefixPanel.Children.Insert($PrefixPanel.Children.Count - 1, $nb)
    $nb.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
    Mark-PrefixesDirty
})
# 加载已保存的自定义前缀
foreach ($csym in $script:customPrefixes) {
    $cbtn = New-CustomPrefixButton $csym
    $PrefixPanel.Children.Add($cbtn) | Out-Null
}

$PrefixPanel.Children.Add($btnCustom) | Out-Null

$BtnSavePrefixes.Add_Click({
    $saved = Save-CustomPrefixes
    $msg = $PrefixSaveStatus.Text
    $win = $script:mainWindow
    if ($win) { $win.Topmost = $false }
    try {
        if ($saved) {
            [System.Windows.MessageBox]::Show($msg, "保存成功", "OK", "Information") | Out-Null
        } else {
            [System.Windows.MessageBox]::Show($msg, "保存失败", "OK", "Error") | Out-Null
        }
    } finally {
        if ($win) {
            $win.Topmost = $true
            $win.Activate() | Out-Null
        }
    }
})
Update-SavePrefixesButton

# ====== 上下公差符号按钮（互斥） ======
function New-SignButton($text, $panel, $handler, $isActive, $fgColor) {
    $btn = New-Object System.Windows.Controls.Button
    $btn.Content = $text
    $btn.Width = 34
    $btn.Height = 32
    $btn.FontSize = if ($text -eq "无") { 11 } else { 15 }
    $btn.FontWeight = "Medium"
    $btn.Cursor = "Hand"
    $btn.Foreground = $fgColor
    $btn.Margin = New-Object System.Windows.Thickness(0, 0, 3, 0)
    $btn.BorderThickness = New-Object System.Windows.Thickness(1)
    if ($isActive) {
        $btn.Background = "#3b4b6b"
        $btn.BorderBrush = "#5b7fcc"
    } else {
        $btn.Background = "#2a2d35"
        $btn.BorderBrush = "#353840"
    }
    $btn.Add_Click($handler)
    $panel.Children.Add($btn) | Out-Null
    return $btn
}

# 上公差：+  −  无
$btnUpPlus  = New-SignButton "+"  $UpperSignPanel { $script:upperSign = "+";  Highlight-OneInPanel $UpperSignPanel $btnUpPlus;  Update-Preview } $true  "#6bdb8c"
$btnUpMinus = New-SignButton "−"  $UpperSignPanel { $script:upperSign = "−";  Highlight-OneInPanel $UpperSignPanel $btnUpMinus; Update-Preview } $false "#6bdb8c"
$btnUpNone  = New-SignButton "无" $UpperSignPanel { $script:upperSign = "无"; Highlight-OneInPanel $UpperSignPanel $btnUpNone;  Update-Preview } $false "#7e818a"

# 下公差：−  +  无
$btnLoMinus = New-SignButton "−"  $LowerSignPanel { $script:lowerSign = "−";  Highlight-OneInPanel $LowerSignPanel $btnLoMinus; Update-Preview } $true  "#e07070"
$btnLoPlus  = New-SignButton "+"  $LowerSignPanel { $script:lowerSign = "+";  Highlight-OneInPanel $LowerSignPanel $btnLoPlus;  Update-Preview } $false "#e07070"
$btnLoNone  = New-SignButton "无" $LowerSignPanel { $script:lowerSign = "无"; Highlight-OneInPanel $LowerSignPanel $btnLoNone;  Update-Preview } $false "#7e818a"

# ====== 模式切换按钮（逐个创建，硬编码模式名） ======
function New-ModeButton($text, $modeTag, $isActive, $rowPanel) {
    $btn = New-Object System.Windows.Controls.Button
    $btn.Content = $text
    $btn.Tag = $modeTag
    $btn.Width = 88
    $btn.Height = 36
    $btn.FontSize = 14
    $btn.FontWeight = "SemiBold"
    $btn.Margin = New-Object System.Windows.Thickness(0, 0, 6, 0)
    $btn.BorderThickness = New-Object System.Windows.Thickness(1)
    $btn.Cursor = "Hand"
    if ($isActive) {
        $btn.Background = "#3b4b6b"
        $btn.BorderBrush = "#5b7fcc"
        $btn.Foreground = "#d0dbff"
    } else {
        $btn.Background = "#2a2d35"
        $btn.BorderBrush = "#353840"
        $btn.Foreground = "#7e818a"
    }
    $rowPanel.Children.Add($btn) | Out-Null
    return $btn
}

# Row 1: 上下标, ± 输入, IT14 查询
$mb1 = New-ModeButton "上下标" "UpDown" $true $ModeRow1
$mb1.Add_Click({
    $script:tolMode = "UpDown"
    Style-ModeButtons "UpDown"
    Set-ModePanelVisibility "UpDown"
    $UpperVal.Text = ""; $LowerVal.Text = ""; $SymVal.Text = ""; $SuffixVal.Text = ""
    $MainValue.Text = ""; $StatusText.Text = ""
    $script:selectedPrefix = "Φ"
    Update-PrefixHighlight "Φ"
    Update-Preview
})

$mb2 = New-ModeButton "± 输入" "Sym" $false $ModeRow1
$mb2.Add_Click({
    $script:tolMode = "Sym"
    Style-ModeButtons "Sym"
    Set-ModePanelVisibility "Sym"
    $UpperVal.Text = ""; $LowerVal.Text = ""; $SymVal.Text = ""; $SuffixVal.Text = ""
    $MainValue.Text = ""; $StatusText.Text = ""
    $script:selectedPrefix = "Φ"
    Update-PrefixHighlight "Φ"
    Update-Preview
})

$mb3 = New-ModeButton "IT14 查询" "IT14" $false $ModeRow1
$mb3.Add_Click({
    $script:tolMode = "IT14"
    Style-ModeButtons "IT14"
    Set-ModePanelVisibility "IT14"
    $UpperVal.Text = ""; $LowerVal.Text = ""; $SymVal.Text = ""; $SuffixVal.Text = ""
    $MainValue.Text = ""; $StatusText.Text = ""
    $IT14Result.Text = "——"
    $IT14Result.FontSize = 20
    $IT14Result.Foreground = "#6bdb8c"
    $script:selectedPrefix = "Φ"
    Update-PrefixHighlight "Φ"
    Update-Preview
})

# Row 2: 角度公差, 形位公差
$mb4 = New-ModeButton "角度公差" "Angle" $false $ModeRow2
$mb4.Add_Click({
    $script:tolMode = "Angle"
    Style-ModeButtons "Angle"
    Set-ModePanelVisibility "Angle"
    $UpperVal.Text = ""; $LowerVal.Text = ""; $SymVal.Text = ""; $SuffixVal.Text = ""; $AngleSide.Text = ""
    $MainValue.Text = ""; $StatusText.Text = ""
    $AngleResult.Text = "——"
    $AngleResult.FontSize = 18
    $AngleResult.Foreground = "#6bdb8c"
    $script:selectedPrefix = "Φ"
    Update-PrefixHighlight "Φ"
    Update-Preview
})

$mb5 = New-ModeButton "形位公差" "GDT" $false $ModeRow2
$mb5.Add_Click({
    $script:tolMode = "GDT"
    Style-ModeButtons "GDT"
    Set-ModePanelVisibility "GDT"
    $UpperVal.Text = ""; $LowerVal.Text = ""; $SymVal.Text = ""; $SuffixVal.Text = ""
    $MainValue.Text = ""; $StatusText.Text = ""
    $script:selectedPrefix = "//|Φ"
    Update-PrefixHighlight "//"
    Update-Preview
})

# ====== IT14 实时查询 ======
$MainValue.Add_TextChanged({
    if ($script:tolMode -eq "IT14") {
        $v = $MainValue.Text.Trim()
        if ($v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and [double]$v -gt 0) {
            $half = Get-IT14Half ([double]$v)
            $IT14Result.Text = "± $($half.ToString("0.###")) mm"
            $IT14Result.Foreground = "#6bdb8c"
            $IT14Result.FontSize = 20
        } else {
            $IT14Result.Text = "输入有效数值后自动查询"
            $IT14Result.Foreground = "#555860"
            $IT14Result.FontSize = 14
        }
    }
    Update-Preview
})

# ====== 角度实时查询 ======
function Update-AngleResult {
    $v = $MainValue.Text.Trim()
    $as = $AngleSide.Text.Trim()
    if (-not $v) {
        $AngleResult.Text = "——"
        return
    }
    if ($v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and
        $as -match '^[\d.]+$' -and [double]::TryParse($as, [ref]$null) -and [double]$as -gt 0) {
        $tol = Get-AngleTol ([double]$as)
        $AngleResult.Text = "± $tol"
        $AngleResult.Foreground = "#6bdb8c"
        $AngleResult.FontSize = 18
    } elseif (-not $as) {
        $AngleResult.Text = "请输入短边长度"
        $AngleResult.Foreground = "#555860"
        $AngleResult.FontSize = 14
    } else {
        $AngleResult.Text = "请输入有效数值"
        $AngleResult.Foreground = "#555860"
        $AngleResult.FontSize = 14
    }
}

$AngleSide.Add_TextChanged({
    Update-AngleResult
    Update-Preview
})

# ====== 预览 ======
function Update-Preview {
    $v = $MainValue.Text.Trim()
    $pfx = if ($script:selectedPrefix -eq "无") { "" } else { $script:selectedPrefix }
    $base = $pfx + $v
    $sf = $SuffixVal.Text.Trim()

    if ($script:tolMode -eq "GDT") {
        if (-not $v) {
            $PreviewText.Text = "输入公差值后在此预览"
            $PreviewText.Foreground = "#555860"
            return
        }
        $t = $base
        if ($sf) { $t += "|$sf" }
        $PreviewText.Text = $t
        $PreviewText.Foreground = "#f0f1f2"
        return
    }

    if ($script:tolMode -eq "Angle") {
        $as = $AngleSide.Text.Trim()
        if ($v -and $v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and
            $as -match '^[\d.]+$' -and [double]::TryParse($as, [ref]$null) -and [double]$as -gt 0) {
            $tol = Get-AngleTol ([double]$as)
            $t = "$v°±$tol"
        } elseif (-not $v) {
            $t = "输入数值和短边长度后在此预览"
        } else {
            $t = "请完善数值和短边长度"
        }
        $PreviewText.Text = $t
        $PreviewText.Foreground = "#f0f1f2"
        return
    }

    if ($script:tolMode -eq "IT14") {
        if ($v -and $v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and [double]$v -gt 0) {
            $half = Get-IT14Half ([double]$v)
            $t = "$base±$($half.ToString("0.###"))"
        } elseif (-not $v) {
            $t = "输入数值后自动查询公差"
        } else {
            $t = "请输入有效数值"
        }
        $PreviewText.Text = $t
        $PreviewText.Foreground = "#f0f1f2"
        return
    }

    if ($script:tolMode -eq "Sym") {
        $st = $SymVal.Text.Trim()
        if (-not $v -and -not $st) {
            $PreviewText.Text = "输入数值后在此预览"
            $PreviewText.Foreground = "#555860"
        } else {
            $t = if ($st) { "$base±$st" } else { $base }
            $PreviewText.Text = $t
            $PreviewText.Foreground = "#f0f1f2"
        }
        return
    }

    # 上下标模式
    $ut = $UpperVal.Text.Trim()
    $lt = $LowerVal.Text.Trim()
    if (-not $v -and -not $ut -and -not $lt) {
        $PreviewText.Text = "输入数值后在此预览"
        $PreviewText.Foreground = "#555860"
        return
    }
    $us = if ($script:upperSign -eq "无") { "" } else { $script:upperSign }
    $ls = if ($script:lowerSign -eq "无") { "" } else { $script:lowerSign }
    if ($ut -and $lt -and $us -eq "+" -and $ls -eq "−" -and $ut -eq $lt) {
        $t = "$base±$ut"
    } else {
        $t = $base
        if ($ut) { $t += "$us$ut" }
        if ($lt) { $t += "$ls$lt" }
    }
    $PreviewText.Text = $t
    $PreviewText.Foreground = "#f0f1f2"
}

$UpperVal.Add_TextChanged({ Update-Preview })
$LowerVal.Add_TextChanged({ Update-Preview })
$SymVal.Add_TextChanged({ Update-Preview })
$SuffixVal.Add_TextChanged({ Update-Preview })

# ====== 写入 Excel ======
$BtnWrite.Add_Click({
    $v = $MainValue.Text.Trim()
    if (-not $v) {
        $StatusText.Text = "请先输入尺寸数值"
        $StatusText.Foreground = "#e07070"
        return
    }
    $StatusText.Text = "正在写入..."
    $StatusText.Foreground = "#d0d3da"

    try {
        $excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    } catch {
        $StatusText.Text = "未检测到 Excel，请先打开 Excel"
        $StatusText.Foreground = "#e07070"
        return
    }
    $cell = $excel.ActiveCell
    if ($cell -eq $null) {
        $StatusText.Text = "未选中单元格，请在 Excel 中点击一个单元格"
        $StatusText.Foreground = "#e07070"
        return
    }

    $pfx = if ($script:selectedPrefix -eq "无") { "" } else { $script:selectedPrefix }
    $base = $pfx + $v
    $sf = $SuffixVal.Text.Trim()

    # --- 形位公差 ---
    if ($script:tolMode -eq "GDT") {
        $t = $base
        if ($sf) { $t += "|$sf" }
        $cell.Value2 = $t
        $cell.Characters().Font.Superscript = $false
        $cell.Characters().Font.Subscript = $false
        $StatusText.Text = "已写入: $t"
        $StatusText.Foreground = "#6bdb8c"
        return
    }

    # --- 角度公差 ---
    if ($script:tolMode -eq "Angle") {
        $as = $AngleSide.Text.Trim()
        if (-not $as -or -not ($as -match '^[\d.]+$') -or -not [double]::TryParse($as, [ref]$null) -or [double]$as -le 0) {
            $StatusText.Text = "请输入有效短边长度"
            $StatusText.Foreground = "#e07070"
            return
        }
        $tol = Get-AngleTol ([double]$as)
        $t = "$v°±$tol"
        $cell.Value2 = $t
        $cell.Characters().Font.Superscript = $false
        $cell.Characters().Font.Subscript = $false
        $StatusText.Text = "已写入: $t"
        $StatusText.Foreground = "#6bdb8c"
        return
    }

    # --- IT14 ---
    if ($script:tolMode -eq "IT14") {
        if (-not ($v -match '^[\d.]+$') -or [double]$v -le 0) {
            $StatusText.Text = "请输入有效数值"
            $StatusText.Foreground = "#e07070"
            return
        }
        $half = Get-IT14Half ([double]$v)
        $t = "$base±$($half.ToString("0.###"))"
        $cell.Value2 = $t
        $cell.Characters().Font.Superscript = $false
        $cell.Characters().Font.Subscript = $false
        $StatusText.Text = "已写入: $t"
        $StatusText.Foreground = "#6bdb8c"
        return
    }

    # --- ± 输入 ---
    if ($script:tolMode -eq "Sym") {
        $st = $SymVal.Text.Trim()
        $t = if ($st) { "$base±$st" } else { $base }
        $cell.Value2 = $t
        $cell.Characters().Font.Superscript = $false
        $cell.Characters().Font.Subscript = $false
        $StatusText.Text = "已写入: $t"
        $StatusText.Foreground = "#6bdb8c"
        return
    }

    # --- 上下标 ---
    $ut = $UpperVal.Text.Trim()
    $lt = $LowerVal.Text.Trim()
    $us = if ($script:upperSign -eq "无") { "" } else { $script:upperSign }
    $ls = if ($script:lowerSign -eq "无") { "" } else { $script:lowerSign }

    # 对称公差自动合并为 ±
    if ($ut -and $lt -and $us -eq "+" -and $ls -eq "−" -and $ut -eq $lt) {
        $t = "$base±$ut"
        $cell.Value2 = $t
        $cell.Characters().Font.Superscript = $false
        $cell.Characters().Font.Subscript = $false
        $StatusText.Text = "已写入: $t"
        $StatusText.Foreground = "#6bdb8c"
        return
    }

    $upperText = if ($ut) { "$us$ut" } else { "" }
    $lowerText = if ($lt) { "$ls$lt" } else { "" }
    $t = $base + $upperText + $lowerText
    $cell.Value2 = $t

    if ($upperText.Length -gt 0) {
        $cell.Characters($base.Length + 1, $upperText.Length).Font.Superscript = $true
    }
    if ($lowerText.Length -gt 0) {
        $cell.Characters($base.Length + $upperText.Length + 1, $lowerText.Length).Font.Subscript = $true
    }
    $StatusText.Text = "已写入: $t"
    $StatusText.Foreground = "#6bdb8c"
})

# ====== 复制 ======
$BtnCopy.Add_Click({
    $v = $MainValue.Text.Trim()
    if (-not $v) {
        $StatusText.Text = "请先输入尺寸数值"
        $StatusText.Foreground = "#e07070"
        return
    }
    $pfx = if ($script:selectedPrefix -eq "无") { "" } else { $script:selectedPrefix }
    $base = $pfx + $v
    $sf = $SuffixVal.Text.Trim()
    $text = ""

    if ($script:tolMode -eq "GDT") {
        $text = $base
        if ($sf) { $text += "|$sf" }
    } elseif ($script:tolMode -eq "Angle") {
        $as = $AngleSide.Text.Trim()
        if ($v -and $v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and
            $as -match '^[\d.]+$' -and [double]::TryParse($as, [ref]$null) -and [double]$as -gt 0) {
            $tol = Get-AngleTol ([double]$as)
            $text = "$v°±$tol"
        } else {
            $text = "$v°"
        }
    } elseif ($script:tolMode -eq "IT14") {
        if ($v -match '^[\d.]+$' -and [double]$v -gt 0) {
            $half = Get-IT14Half ([double]$v)
            $text = "$base±$($half.ToString("0.###"))"
        } else {
            $text = $base
        }
    } elseif ($script:tolMode -eq "Sym") {
        $st = $SymVal.Text.Trim()
        $text = if ($st) { "$base±$st" } else { $base }
    } else {
        $ut = $UpperVal.Text.Trim()
        $lt = $LowerVal.Text.Trim()
        $us = if ($script:upperSign -eq "无") { "" } else { $script:upperSign }
        $ls = if ($script:lowerSign -eq "无") { "" } else { $script:lowerSign }
        if ($ut -and $lt -and $us -eq "+" -and $ls -eq "−" -and $ut -eq $lt) {
            $text = "$base±$ut"
        } else {
            $text = $base
            if ($ut) { $text += "$us$ut" }
            if ($lt) { $text += "$ls$lt" }
        }
    }
    [System.Windows.Forms.Clipboard]::SetText($text)
    $StatusText.Text = "已复制到剪贴板"
    $StatusText.Foreground = "#6bdb8c"
})

# ====== 清空 ======
$BtnClear.Add_Click({
    $MainValue.Text = ""
    $UpperVal.Text = ""
    $LowerVal.Text = ""
    $SymVal.Text = ""
    $SuffixVal.Text = ""
    $AngleSide.Text = ""
    $IT14Result.Text = "——"
    $IT14Result.FontSize = 20
    $IT14Result.Foreground = "#6bdb8c"
    $AngleResult.Text = "——"
    $AngleResult.FontSize = 18
    $AngleResult.Foreground = "#6bdb8c"
    $script:upperSign = "+"
    $script:lowerSign = "−"
    Highlight-OneInPanel $UpperSignPanel $btnUpPlus
    Highlight-OneInPanel $LowerSignPanel $btnLoMinus
    Style-ModeButtons "UpDown"
    $script:tolMode = "UpDown"
    Set-ModePanelVisibility "UpDown"
    $script:selectedPrefix = "Φ"
    Update-PrefixHighlight "Φ"
    $PreviewText.Text = "输入数值后在此预览"
    $PreviewText.Foreground = "#555860"
    $StatusText.Text = ""
    $MainValue.Focus()
})

# ====== 快捷键 ======
$window.Add_KeyDown({
    if ($_.Key -eq "Enter" -and [System.Windows.Input.Keyboard]::Modifiers -eq "Control") {
        $BtnWrite.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
    }
    if ($_.Key -eq "Escape") {
        $BtnClear.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
    }
})

$MainValue.Focus()
if (-not [System.Windows.Application]::Current) {
    $app = New-Object System.Windows.Application
} else {
    $app = [System.Windows.Application]::Current
}
$null = $app.Run($window)