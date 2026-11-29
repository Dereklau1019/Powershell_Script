#Requires -Version 5.1
<#
.SYNOPSIS
  Export_SP2013_SiteGroupPermission 的 WPF GUI 版本（Windows PowerShell 5.1）。
.DESCRIPTION
  架構對應：
  - CSOM DLL 路徑        -> TxtDllClient / TxtDllRuntime（預設 15\ISAPI，可改用同目錄 ISAPI）
  - $siteUrls            -> TxtSites
  - $outputFolder        -> TxtOutputFolder
  - $groupNamePerfix     -> TxtGroupPrefix（沿用原變數名稱的前綴意義）
  - $validUsersArray     -> 內建 642 人白名單，或 TxtWhitelistFile 覆蓋（一行一個帳號）
  - $filterRegex         -> TxtFilterRegex
  - 群組成員、白名單、SID/DKCRC 過濾與 CSV 欄位維持原邏輯
  - CSOM 查詢在背景 Runspace 執行
.NOTES
  建議執行：
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\Export_SP2013_SiteGroupPermission_掃瞄及輸出_GUI.ps1"
  非 Windows PowerShell 5.1 STA 時會自動重新開啟。
  不需要本機系統管理員；帳戶需能讀取網站群組，並可寫入輸出資料夾。
#>
$winPs = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$isWindowsPowerShell = ($PSVersionTable.PSEdition -eq 'Desktop') -or ($PSVersionTable.PSVersion.Major -le 5)
$isSta = [System.Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA'
if ($env:GUI_SELFTEST -ne '1' -and ((-not $isWindowsPowerShell) -or (-not $isSta))) {
    if (-not (Test-Path -LiteralPath $winPs)) { Write-Error '找不到 Windows PowerShell 5.1，無法啟動 WPF 介面。'; return }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $winPs
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -File "' + $PSCommandPath + '"'
    $psi.WorkingDirectory = Split-Path -Parent $PSCommandPath
    $psi.UseShellExecute = $true
    [void][System.Diagnostics.Process]::Start($psi)
    if ($MyInvocation.InvocationName -ne '.') { exit 0 }
    return
}
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms
$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="匯出 SP2013 網站群組權限"
        Height="860" Width="1000" MinHeight="700" MinWidth="900"
        WindowStartupLocation="CenterScreen" Background="#F3F3F3"
        FontFamily="Microsoft JhengHei UI" FontSize="13"
        UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <Style x:Key="PrimaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="White"/><Setter Property="Background" Value="#0067C0"/>
      <Setter Property="Padding" Value="18,8"/><Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="MinWidth" Value="120"/><Setter Property="FontSize" Value="14"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="TplBd" Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplBd" Property="Background" Value="#005A9E"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="TplBd" Property="Background" Value="#B4B4B4"/><Setter Property="Foreground" Value="#F7F7F7"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="SecondaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="#1A1A1A"/><Setter Property="Background" Value="#F7F7F7"/><Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Padding" Value="12,6"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="MinWidth" Value="90"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="TplBd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplBd" Property="Background" Value="#EAEAEA"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="TplBd" Property="Background" Value="#F0F0F0"/><Setter Property="Foreground" Value="#9A9A9A"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="8,5"/><Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="FontSize" Value="13"/>
    </Style>
  </Window.Resources>
  <Grid Margin="20">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/>
    </Grid.RowDefinitions>
    <StackPanel Grid.Row="0" Margin="0,0,0,12">
      <TextBlock Text="匯出網站群組與成員權限" FontSize="22" FontWeight="SemiBold" Foreground="#1A1A1A"/>
      <TextBlock TextWrapping="Wrap" Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12" Text="讀取網站群組、成員與直接權限。可沿用內建白名單，或改用外部帳號清單。查詢在背景執行。"/>
    </StackPanel>
    <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" MaxHeight="390" Margin="0,0,0,12">
      <Border x:Name="FormRoot" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="16">
        <StackPanel>
          <TextBlock Text="SharePoint CSOM 組件" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDllClient" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseDllClient" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDllRuntime" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseDllRuntime" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
            <Button x:Name="BtnUseLocalIsapi" Content="改用同目錄 ISAPI" Style="{StaticResource SecondaryButton}"/>
            <Button x:Name="BtnUseOriginalIsapi" Content="還原原始路徑" Style="{StaticResource SecondaryButton}"/>
          </StackPanel>
          <TextBlock Text="網站 URL（每行一個）" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <TextBox x:Name="TxtSites" Height="68" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" VerticalContentAlignment="Top"/>
          <Grid Margin="0,12,0,0">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <TextBlock Text="輸出資料夾" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <Grid>
                <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                <TextBox x:Name="TxtOutputFolder" Grid.Column="0" Margin="0,0,8,0"/>
                <Button x:Name="BtnBrowseOutput" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
              </Grid>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <TextBlock Text="NAS 群組名稱前綴" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtGroupPrefix"/>
            </StackPanel>
          </Grid>
          <TextBlock Text="白名單檔案（選填，一行一個帳號；有填寫時會覆蓋內建名單）" FontWeight="SemiBold" Margin="0,12,0,4"/>
          <Grid Margin="0,0,0,6">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtWhitelistFile" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseWhitelist" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <CheckBox x:Name="ChkUseEmbedded" Content="未指定檔案時使用內建白名單" IsChecked="True"/>
          <TextBlock x:Name="TxtWhitelistHint" TextWrapping="Wrap" Foreground="#666666" FontSize="12" Margin="0,4,0,8"/>
          <TextBlock Text="排除用正則表達式（SID 或 DKCRC）" FontWeight="SemiBold" Margin="0,4,0,4"/>
          <TextBox x:Name="TxtFilterRegex" FontFamily="Consolas"/>
        </StackPanel>
      </Border>
    </ScrollViewer>
    <Grid Grid.Row="2" Margin="0,0,0,12">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="0,0,0,8">
        <Button x:Name="BtnStart" Content="開始執行" Style="{StaticResource PrimaryButton}"/>
        <Button x:Name="BtnCancel" Content="取消" Style="{StaticResource SecondaryButton}" IsEnabled="False"/>
        <Button x:Name="BtnClearLog" Content="清除日誌" Style="{StaticResource SecondaryButton}"/>
      </StackPanel>
      <ProgressBar x:Name="PrgMain" Grid.Row="1" Height="8" Minimum="0" Maximum="100" Foreground="#0067C0" Background="#E5E5E5" BorderThickness="0" Margin="0,0,0,6"/>
      <TextBlock x:Name="TxtStatus" Grid.Row="2" Foreground="#5F5F5F" Text="就緒"/>
    </Grid>
    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="12">
      <DockPanel>
        <TextBlock DockPanel.Dock="Top" Text="執行日誌" FontWeight="SemiBold" Margin="0,0,0,8"/>
        <TextBox x:Name="TxtLog" IsReadOnly="True" FontFamily="Consolas" FontSize="12" BorderBrush="#E5E5E5" BorderThickness="1"
                 Background="#FFFFFF" Foreground="#1A1A1A" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                 TextWrapping="NoWrap" AcceptsReturn="True" IsUndoEnabled="False" VerticalContentAlignment="Top"/>
      </DockPanel>
    </Border>
  </Grid>
</Window>
"@
$embeddedWhitelist = @'
LEECHRIS
DKKLAI
FALCONLE
LEUNGKHO
JACOBLI
HILBERT
N053248
JOEWONG
TWCWONG
N053569
DARRENWU
MKMHO
LTKOON
JKFLEE
LKPLEE
TFLO
NYHNG
STWSO
KTKYIU
WAIKUEN
MICHAELA
LAMALVIN
BILLYLO
MCKWAN
WILFREDY
EPSUSR03
EPSUSR04
SIMSUSR01
SIMSUSR02
SIMSUSR03
MLHUI
EVANLAU
WYCHAK
BRIANCKK
N052081
YINGCHAN
AA50679
JCCCHAN
JSHCHAN
RCHCHAN
STEVCHAN
CHANVIVI
KENCHAU
LEOCHAU
AVERICLP
CHENGD
IANCHENG
PAKCHENG
KWOKS
A807898
N053789
BRIANCKF
CHYCC
AD51705
KARINC
AA50687
MINGKAIC
PHOEBEKY
RONALDC
STEPCSF
MEGCHIA
CHERRYPS
N008406
A705216
KENNETHC
VCHOW
WINCYC
ACLCHUNG
AILEENC
ECHUNG
RINGOCKW
SCLCHUNG
SMSCHUNG
STANLEYF
ZOEF
AD51231
HKFUNG
GEORGEF
IVANFKL
SHH
STHHA
AD51989
LONGMAN
SIMONHKM
GPHHUI
JOHNCMH
TOTOHUI
RIEONG
AJOHNSON
DOLLYKAN
ABBYKONG
STEPK
OWENKWAN
VARGASK
ANNIEK
CCKWOK
JULIANK
TOBYKWOK
VIENNAKT
KWONGSF
LAICF
AARONLAM
HSHLAM
LINGLAM
TIMLTS
YCSLAM
ALANLAU
BECKILAU
CYRUSHO
CHIHOLAU
FENWICK
WAILAU
LAWHT
CATHYLEE
CWLEE
DIXONLEE
JOEYLYK
MICKYLEE
LEEREX
AHSLEUNG
N053580
CHFLEUNG
JKCLEUNG
KARENLKL
MKYLEUNG
PMFLEUNG
TIMLEUNG
VICKYLCW
LIHARRY
HKLI
MYLI
TTKLIN
ALEXLIU
NELSONCW
CLOGRONO
JLO
VLOKAVIR
KHLO
CYLO
EVAMA
CHERRYM
CHRISMAK
MACMKEL
AA50548
POLLYMOK
SAMUEL
MMFNG
VHHNG
MICHAELP
PHUTAK
EDDIESIO
CWSIT
JOESIT
CKWSIU
GNMSO
AD51200
VSSM
CSSTAI
TDARREN
PMTANG
KSTANG
VICKITWK
WKLTANG
AA50059
SAMTO
EVATST
HTSANG
IPMTSANG
BRIANTSE
ANDYTTON
CSWTSUI
FIONATS
AD51043
AD50971
JORGE
AA50720
WAITYAN
GARYWAN
WSTEPHEN
WILSONYP
ELLENYK
FRANKWCF
HELENWHL
KPFWONG
LEWISW
STCWONG
WONGTI
VWYWONG
WAITATW
YANJWONG
JASONWOO
KELVINW
FANWOO
WUPAKK
N053405
BYFYAU
SLYEUNG
YEUNGYW
DAISYYPS
EKWYUEN
JKFYUEN
KKHYU
KKYUNG
PCYU
TINA
N052990
SAMWKS
CBUT
N008786
CHINCH
A407671
SMCHIU
AD50906
AA51225
RICKYCHU
CLARKJY
N052238
WWFUNG
RHUNG
FKKO
AOYLEUNG
CALVINKP
PAULLI
KSSO
CHUNMAN
BILLTANG
AD51055
SHARONT
KWTSUI
N052102
N053699
VICYIP
N051975
RCWLEUNG
SHMLEUNG
MARGARETN
JACKSONW
AA50908
CPBEN
DENISEC
PHOEBEC
SARAC
TCYCHAN
N008101
N052189
KENNYHO
KANEHUAN
KHHUI
IONGKK
SIMONKAN
AD51119
KKWKWONG
HCLLAI
LAIRICO
LLWRLAI
TLAI
LCYLAM
KKLLAM
KEVINLAM
YANMING
LCFUNG
PMPLAU
GRACELWM
KWKLEUNG
KIMLOY
LEUNGSS
LEUNGKC
N008076
N008075
N053147
KEITHNG
PAUCL
TPOP
AD51229
N053797
JOESHUM
SIURYAN
TKSSO
JLLTAN
CHARLIET
TSANGWM
CKTSEKT
AD50918
COWONG
EVAW
KMKELVIN
LEWISCK
NWONG
N053849
AA51880
IVANYU
SCYUNG
ANGUSCPL
N052285
DEREKMKH
DKHCHAM
HOSUMC
JSKCHAN
N053292
CWYCHAN
CHILARIE
HOCHUAN
DAVECKH
DAVISCLM
VALIANC
YHCHONG
AMYCHOW
MATTHEWC
YTFUNG
BILLYHO
HJASMINE
DARWIN
VICTORIA
AYMKAN
N052074
AD50939
IVANKWAN
DKWOK
FREDKWOK
JASONKTC
IVANLWS
RONLAM
HUNGLAM
KAIWAIL
LAWCHIF
SHLAW
THOMASLT
DONLKY
JOSLEE
MWMLEE
ROYLEE
EKWLEUNG
LWAIKIT
VWYLEUNG
EDANLI
JACKYM
LAINO
N053104
MOKJIMMY
ENGAI
NGYUMAN
DNWH
NGNEIL
NGSAMUEL
RQSHI
ANGUSSO
N052145
RALPHTAM
ANGUSLI
MTCF
TCHTSE
KKKTSE
TIMMINST
TSUICKIN
ALANTCK
SKHWONG
FWUN
AA50684
FUNGYUEN
TOMMYCTF
STEVENKL
ERICCSK
N052195
AD51040
JACKSONC
FWC
KIRSTENL
CHEUKKIU
LOUISL
LEEVIN
SIUCHILI
MYLIU
SHADOWNG
WYSIN
VSHTO
CTYWONG
DKCYIM
CANDY
CHMCHAN
CHANCM
YATSHING
AKHCHENG
WCHY
ERICCHM
TOMMYC
FONGCK
WILSONWC
TCSHUI
KSKAN
WSCKWAN
DUNCANL
LAMHW
KHKLAU
EMMALSK
KKSLI
TRACYLCT
SHINGNG
JKMNG
KAYANNG
LEANNE
TSEERIYL
AD50658
KELVINKH
PCYWONG
SCYWONG
WULESLEY
IWYYEUNG
TOMMYYIP
CWYHON
JACKIEYY
DILYSBUT
PENNIEC
MANCHEN
CEUNICE
FANDYCH
AA50694
HELLAS
WTCHU
SCFHO
AA50478
GCHKWOK
N007943
HAUKINGL
DORIS
LEUNGPS
LCYRUS
N053743
JSWLI
JOEYLO
RICKYLOWE
KYM
HELENN
ALEXNG
DANIELNG
PANLUNG
KTTAM
YMTANG
KENTT
HKTSUI
EVELYNW
APWANG
ANDERSCW
N053856
LOGANWKW
WONGR
THYWONG
WFWONG
LAWTYYAM
JOHNYEE
APRIL
CKYICK
KEITHYIM
EDENYIP
KLCHUNG
CLHCHOW
CATHYCKY
BENSONW
WILSONCK
TONYTY
MKELVIN
ALISONTY
WPTAM10
CALVINAY
JOYCEWS
LEONCSL
YTPCHAN
YKLCHAN
CLKCHAU
ANSONCTC
FFCHI
WTCHONG
DAISYLAW
TERRYLAW
AUGLEE
JANETLTY
KAHOLEU
LEUNGQKL
ANGELLUN
BENLUNHB
BENNYNG
ROYPONG
TERRYSIT
ANSONSIU
LENZTANG
PHTANG
KLYTO
HWTSANG
MYTTSANG
JKHTSE
LEOTSOI
ALANWONG
HENRYW
MWCWONG
LHLEUNG
ITWWONG
AA50851
IVANFONG
A806174
CHANCYIU
FWYCHAN
HPCHAN
A707552
KINSHAN
CLPCHAN
PAULCTL
RCMCHAN
TSZKIN
WHYCHAN
CWTWILL
CHINWAN
JOHANHT
RICCHENG
CMCHEUNG
HONKUENC
TKCC
CTZEKIN
WKCHIK
KWCHIU2
CHONGCH
AD51293
JACKCHOW
MINGYIN
TOMAXCYK
CHUIKS
FONGWY
CHIHOFU
FKFFUNG
HOELAINE
ELVINHO
IHNHO
PYHSU
WCKKAN
CHKONG
KWANSAM
YWKWAN
LOUISLAI
KTERRYLI
KWLAM2
YKLAM
LAUCHIK
DICKYLAU
CARRIELE
KHKLEE
N052667
BRYANL
GARYLSW
LEUNGHC
DORISL
MATLI
LIMANHO
ANDREWLIN
BETTINA
N053427
MAHS
YCNEE
AWNNG
NGNICK
SWNIEN
JERRYS
ISASIN
SNSSIU
VWTSO
ANGIETAI
YSTAM
WTTANG
RYANTANG
TONYTANG
JYHTUNG
ANSONWAN
CHITANW
CHIKITW
WHOLAM
LOUISWYF
MIKEWONG
WTERENCE
N052458
HCWU2
N053524
N053177
WKWYIP
AD51716
ECHOCHAN
HEIDIHY
AA50899
KEN123
MARYCHAN
TAKWAI
CHENGKL
WCHENG
CKC
TONYCHU
WYCHU
ALEXFUNG
A007804
BHO
DOROTHY
AD51277
GRACEKEI
SK
AD51002
ANDYLAM
N052241
JOYCELAU
AD50945
AD51048
N053853
KITYINGL
MARCOLI
AD51107
KONGLO
FLORALO
POLLYLUI
AA50061
A707841
AD50772
N053591
THOMASNG
A807346
POKT
CYSHEK
FFYSHUM
YUKWAI
KTW
JACKYW
NELSONWW
RUDYWONG
YHYANG
JESSYAN
ANITAY
KATIEY
ROYYUE
KHEDWARD
SHAWONG
SSKMADM_S
RYANLI
CCRYSTAL
KKITCHAN
YYWCHAN
HMCHAU
A552005
SAMC
EDDIECCH
'@
$stringReader = New-Object System.IO.StringReader $xaml
$xmlReader = [System.Xml.XmlReader]::Create($stringReader)
try { $window = [Windows.Markup.XamlReader]::Load($xmlReader) }
catch { Write-Error ("無法載入介面： " + $_.Exception.Message); return }
finally { $xmlReader.Close(); $stringReader.Dispose() }
function Get-Ctrl([string]$Name) {
    $ctrl = $window.FindName($Name)
    if (-not $ctrl) { throw "找不到控制項：$Name" }
    return $ctrl
}
$formRoot = Get-Ctrl 'FormRoot'
$txtDllClient = Get-Ctrl 'TxtDllClient'
$txtDllRuntime = Get-Ctrl 'TxtDllRuntime'
$txtSites = Get-Ctrl 'TxtSites'
$txtOutput = Get-Ctrl 'TxtOutputFolder'
$txtPrefix = Get-Ctrl 'TxtGroupPrefix'
$txtWhitelist = Get-Ctrl 'TxtWhitelistFile'
$chkEmbedded = Get-Ctrl 'ChkUseEmbedded'
$txtHint = Get-Ctrl 'TxtWhitelistHint'
$txtRegex = Get-Ctrl 'TxtFilterRegex'
$btnBrowseDllClient = Get-Ctrl 'BtnBrowseDllClient'
$btnBrowseDllRuntime = Get-Ctrl 'BtnBrowseDllRuntime'
$btnUseLocalIsapi = Get-Ctrl 'BtnUseLocalIsapi'
$btnUseOriginalIsapi = Get-Ctrl 'BtnUseOriginalIsapi'
$btnBrowseOutput = Get-Ctrl 'BtnBrowseOutput'
$btnBrowseWhitelist = Get-Ctrl 'BtnBrowseWhitelist'
$btnStart = Get-Ctrl 'BtnStart'
$btnCancel = Get-Ctrl 'BtnCancel'
$btnClearLog = Get-Ctrl 'BtnClearLog'
$prgMain = Get-Ctrl 'PrgMain'
$txtStatus = Get-Ctrl 'TxtStatus'
$txtLog = Get-Ctrl 'TxtLog'
$script:OriginalClient = 'C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.dll'
$script:OriginalRuntime = 'C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.Runtime.dll'
$script:LocalClient = Join-Path (Join-Path $PSScriptRoot 'ISAPI') 'Microsoft.SharePoint.Client.dll'
$script:LocalRuntime = Join-Path (Join-Path $PSScriptRoot 'ISAPI') 'Microsoft.SharePoint.Client.Runtime.dll'
$txtDllClient.Text = $script:OriginalClient
$txtDllRuntime.Text = $script:OriginalRuntime
$txtSites.Text = 'http://ishare02.mtr.com.hk/s/cop/env'
$txtOutput.Text = 'D:\PI2023036\SiteGroupPermission'
$txtPrefix.Text = 'CWP_s_cop_env_'
$txtRegex.Text = '(?:c:0\+\.w\|s-1-5-\d+(?:-\d+){1,14}|DKCRC\\[^;]+)'
$embeddedCount = @($embeddedWhitelist -split "`r`n|`n|`r" | Where-Object { $_.Trim() -ne '' }).Count
$txtHint.Text = "內建白名單共 $embeddedCount 個帳號，與原始腳本相同。外部檔案以 # 開頭的行會被略過。"
$syncHash = [hashtable]::Synchronized(@{
    LogLines = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
    WorkerState = 'Idle'; WorkerMessage = ''; ProgressValue = 0; ProgressIndeterminate = $false
    StatusMessage = '就緒'; CancelRequested = $false; Config = $null
})
$script:CurrentPs = $null; $script:CurrentRs = $null; $script:AsyncResult = $null
$script:AsyncEnded = $true; $script:WatchWorker = $false; $script:LastProgressMode = ''; $script:LastStatus = ''
function Write-LocalLog([string]$Message, [string]$Level) {
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $txtLog.AppendText($line + [Environment]::NewLine); $txtLog.ScrollToEnd()
}
function Get-TextLines([string]$Text) {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($Text -split "`r`n|`n|`r")) {
        $trim = $line.Trim()
        if ($trim.Length -gt 0 -and -not $trim.StartsWith('#')) { [void]$list.Add($trim) }
    }
    return ,$list.ToArray()
}
$workerScript = @'
$ErrorActionPreference = 'Continue'
function Write-UiLog {
    param([string]$Message, [string]$Level)
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    [void]$syncHash.LogLines.Add($line)
}
function Add-CsomAssembly([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { throw "找不到 DLL：$path" }
    $full = [System.IO.Path]::GetFullPath($path)
    foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) {
        try {
            if ($asm.Location -and ([string]::Compare($asm.Location, $full, $true) -eq 0)) {
                Write-UiLog "組件已載入，略過：$full" 'INFO'
                return
            }
        } catch {}
    }
    Add-Type -Path $full
    Write-UiLog "已載入：$full" 'INFO'
}
function Get-AccountLines([string]$Text) {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($Text -split "`r`n|`n|`r")) {
        $trim = $line.Trim()
        if ($trim.Length -gt 0 -and -not $trim.StartsWith('#')) { [void]$list.Add($trim) }
    }
    return ,$list.ToArray()
}
try {
    $cfg = $syncHash.Config
    $siteUrls = @($cfg.SiteUrls)
    $outputFolder = [string]$cfg.OutputFolder
    $groupNamePerfix = [string]$cfg.GroupPrefix
    $filterRegex = [string]$cfg.FilterRegex
    $dateSuffix = Get-Date -Format 'yyyyMMdd_HHmmss'
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '正在載入 SharePoint CSOM...'
    Add-CsomAssembly ([string]$cfg.DllRuntime)
    Add-CsomAssembly ([string]$cfg.DllClient)
    $users = @()
    if (-not [string]::IsNullOrWhiteSpace([string]$cfg.WhitelistFile)) {
        $wl = [string]$cfg.WhitelistFile
        if (-not (Test-Path -LiteralPath $wl)) { throw "找不到白名單檔案：$wl" }
        $users = @(Get-AccountLines ([System.IO.File]::ReadAllText($wl)))
        Write-UiLog ("已讀取外部白名單，共 {0} 個帳號。" -f $users.Count) 'INFO'
    } else {
        $users = @(Get-AccountLines ([string]$cfg.WhitelistText))
        Write-UiLog ("使用內建白名單，共 {0} 個帳號。" -f $users.Count) 'INFO'
    }
    if ($users.Count -eq 0) { throw '白名單是空的。' }
    $validUsersSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($user in $users) { [void]$validUsersSet.Add($user) }
    if (-not (Test-Path -LiteralPath $outputFolder)) {
        New-Item -ItemType Directory -Path $outputFolder | Out-Null
        Write-UiLog "已建立輸出資料夾：$outputFolder" 'INFO'
    }
    $index = 0
    $okSites = 0
    $badSites = 0
    $written = New-Object System.Collections.Generic.List[string]
    foreach ($siteUrl in $siteUrls) {
        if ($syncHash.CancelRequested) {
            $syncHash.WorkerState = 'Cancelled'
            $syncHash.StatusMessage = '已取消'
            $syncHash.WorkerMessage = '作業已取消。已完成的 CSV 會保留。'
            $syncHash.ProgressIndeterminate = $false
            Write-UiLog '使用者已取消作業。' 'WARNING'
            return
        }
        $index++
        $syncHash.ProgressIndeterminate = $false
        $syncHash.ProgressValue = [math]::Round((($index - 1) / $siteUrls.Count) * 100, 0)
        $syncHash.StatusMessage = "正在處理 ($index/$($siteUrls.Count)) $siteUrl"
        Write-UiLog "正在處理網站：$siteUrl" 'INFO'
        $ctx = $null
        try {
            $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
            $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
            $web = $ctx.Web
            $ctx.Load($web)
            $ctx.Load($web.SiteGroups)
            $ctx.Load($web.RoleAssignments)
            $ctx.ExecuteQuery()
            foreach ($group in $web.SiteGroups) {
                if ($syncHash.CancelRequested) { throw 'CANCELLED' }
                $ctx.Load($group.Users)
                $ctx.ExecuteQuery()
            }
            foreach ($ra in $web.RoleAssignments) { $ctx.Load($ra.RoleDefinitionBindings) }
            $ctx.ExecuteQuery()
            $results = New-Object System.Collections.Generic.List[PSObject]
            foreach ($group in $web.SiteGroups) {
                $memberNames = '<Empty>'
                $filteredMemberNames = '<Empty>'
                if ($group.Users.Count -gt 0) {
                    $memberNames = ($group.Users | ForEach-Object {
                        $_.LoginName.Replace('MTRCORP\', '').Replace('i:0#.w|mtrcorp\', '')
                    }) -join '; '
                    $filteredList = New-Object System.Collections.Generic.List[string]
                    foreach ($u in $group.Users) {
                        $login = $u.LoginName.Replace('MTRCORP\', '').Replace('i:0#.w|mtrcorp\', '')
                        if ($login -notmatch $filterRegex -and $validUsersSet.Contains($login)) {
                            $filteredList.Add($login)
                        }
                    }
                    if ($filteredList.Count -gt 0) { $filteredMemberNames = $filteredList -join '; ' }
                }
                $permissionStr = '<No Direct Permissions>'
                $matchedAssignment = $web.RoleAssignments | Where-Object { $_.Member.Id -eq $group.Id }
                if ($null -ne $matchedAssignment) {
                    $permissionStr = ($matchedAssignment.RoleDefinitionBindings | ForEach-Object { $_.Name }) -join '; '
                }
                $results.Add([PSCustomObject]@{
                    'Source Group Name'        = $group.Title
                    'Create NAS AD Group Name' = $groupNamePerfix + $group.Title
                    'Filtered Member'          = $filteredMemberNames
                    'Member List'              = $memberNames
                    'Group Description'        = $group.Description
                    'Permission Level'         = $permissionStr
                    'Hidden Group'             = $group.IsHiddenInUI
                    'Source Site URL'          = $web.Url
                    'Source Site Title'        = $web.Title
                    'Export DateTime'          = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
                })
            }
            $cleanSiteName = ($siteUrl.TrimEnd('/') -split '/')[-1]
            $csvFile = Join-Path $outputFolder ("Export_SiteGroupPermission_Report_${cleanSiteName}_${dateSuffix}.csv")
            if ($results.Count -gt 0) {
                $results | Export-Csv -Path $csvFile -NoTypeInformation -Encoding UTF8 -Force
                Write-UiLog ("成功：{0}（{1} 個群組）-> {2}" -f $siteUrl, $results.Count, $csvFile) 'SUCCESS'
                $written.Add($csvFile)
            } else {
                Write-UiLog "網站沒有群組：$siteUrl" 'WARNING'
            }
            $okSites++
        } catch {
            if ($_.Exception.Message -eq 'CANCELLED' -or $syncHash.CancelRequested) {
                $syncHash.WorkerState = 'Cancelled'
                $syncHash.StatusMessage = '已取消'
                $syncHash.WorkerMessage = '作業已取消。已完成的 CSV 會保留。'
                $syncHash.ProgressIndeterminate = $false
                Write-UiLog '使用者已取消作業。' 'WARNING'
                return
            }
            $badSites++
            Write-UiLog ("網站失敗 {0}：{1}" -f $siteUrl, $_.Exception.Message) 'ERROR'
        } finally {
            if ($ctx) { $ctx.Dispose() }
        }
        $syncHash.ProgressValue = [math]::Round(($index / $siteUrls.Count) * 100, 0)
    }
    $summary = "處理結束。成功 $okSites 個網站，失敗 $badSites 個。"
    if ($written.Count -gt 0) { $summary += " 最後一個報表：$($written[$written.Count - 1])" }
    Write-UiLog $summary 'INFO'
    $syncHash.ProgressValue = 100
    $syncHash.ProgressIndeterminate = $false
    if ($badSites -gt 0 -and $okSites -eq 0) {
        $syncHash.WorkerState = 'Failed'; $syncHash.StatusMessage = '發生錯誤'; $syncHash.WorkerMessage = $summary
    } else {
        $syncHash.WorkerState = 'Completed'; $syncHash.StatusMessage = '完成'; $syncHash.WorkerMessage = $summary
    }
} catch {
    $syncHash.ProgressIndeterminate = $false
    if ($syncHash.CancelRequested) {
        $syncHash.WorkerState = 'Cancelled'; $syncHash.WorkerMessage = '作業已取消。'; $syncHash.StatusMessage = '已取消'
        Write-UiLog '作業已取消。' 'WARNING'
    } else {
        $syncHash.WorkerState = 'Failed'; $syncHash.WorkerMessage = $_.Exception.Message; $syncHash.StatusMessage = '發生錯誤'
        Write-UiLog $_.Exception.Message 'ERROR'
    }
}
'@
function Update-LogView {
    if ($syncHash.LogLines.Count -le 0) { return }
    $batch = $null
    $root = $syncHash.LogLines.SyncRoot
    [System.Threading.Monitor]::Enter($root)
    try { $batch = $syncHash.LogLines.ToArray(); $syncHash.LogLines.Clear() }
    finally { [System.Threading.Monitor]::Exit($root) }
    if ($batch -and @($batch).Count -gt 0) {
        $txtLog.AppendText((@($batch) -join [Environment]::NewLine) + [Environment]::NewLine)
        $txtLog.ScrollToEnd()
    }
}
function Complete-WorkerIfFinished {
    if ($script:AsyncEnded -or -not $script:CurrentPs) { return }
    $state = $script:CurrentPs.InvocationStateInfo.State
    if ($state -eq 'Running' -or $state -eq 'NotStarted') { return }
    if ($syncHash.WorkerState -eq 'Running') {
        $errText = ''
        try { $errText = (($script:CurrentPs.Streams.Error | ForEach-Object { $_.ToString() }) -join [Environment]::NewLine).Trim() } catch {}
        if (-not $errText) { $errText = '背景作業意外結束。' }
        if ($syncHash.CancelRequested) { $syncHash.WorkerState = 'Cancelled'; $syncHash.WorkerMessage = '作業已取消。'; $syncHash.StatusMessage = '已取消' }
        else { $syncHash.WorkerState = 'Failed'; $syncHash.WorkerMessage = $errText; $syncHash.StatusMessage = '發生錯誤' }
    }
    try { $script:CurrentPs.EndInvoke($script:AsyncResult) | Out-Null } catch {}
    try { $script:CurrentPs.Dispose() } catch {}
    try { $script:CurrentRs.Close(); $script:CurrentRs.Dispose() } catch {}
    $script:CurrentPs = $null; $script:CurrentRs = $null; $script:AsyncEnded = $true
}
function Start-BackgroundWorker {
    if ($script:CurrentPs) { try { $script:CurrentPs.Stop() } catch {}; try { $script:CurrentPs.Dispose() } catch {} }
    if ($script:CurrentRs) { try { $script:CurrentRs.Close(); $script:CurrentRs.Dispose() } catch {} }
    $script:AsyncEnded = $false
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('syncHash', $syncHash)
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($workerScript)
    $script:CurrentPs = $ps; $script:CurrentRs = $rs; $script:AsyncResult = $ps.BeginInvoke()
}
function Show-WorkerResult {
    $formRoot.IsEnabled = $true; $btnStart.IsEnabled = $true; $btnCancel.IsEnabled = $false
    $prgMain.IsIndeterminate = $false; $script:LastProgressMode = 'D'
    $finalState = [string]$syncHash.WorkerState; $finalMessage = [string]$syncHash.WorkerMessage
    if ($finalState -eq 'Completed') {
        $prgMain.Value = 100; $txtStatus.Text = '完成'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '完成', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
    } elseif ($finalState -eq 'Cancelled') {
        $txtStatus.Text = '已取消'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '已取消', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
    } else {
        $txtStatus.Text = '發生錯誤'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '發生錯誤', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
}
function Select-Folder([string]$Description, [string]$Current) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $Description; $dlg.ShowNewFolderButton = $true
    if ($Current -and ($Current -notmatch '^\\\\') -and (Test-Path -LiteralPath $Current)) { $dlg.SelectedPath = $Current }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
    return $null
}
function Select-Dll([string]$Title) {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = 'DLL (*.dll)|*.dll|所有檔案 (*.*)|*.*'; $dlg.CheckFileExists = $true; $dlg.Title = $Title
    if ($dlg.ShowDialog() -eq $true) { return $dlg.FileName }
    return $null
}
$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(150)
$timer.Add_Tick({
    Update-LogView
    $status = [string]$syncHash.StatusMessage
    if ($status -ne $script:LastStatus) { $txtStatus.Text = $status; $script:LastStatus = $status }
    $indeterminate = [bool]$syncHash.ProgressIndeterminate
    $mode = 'D'; if ($indeterminate) { $mode = 'I' }
    if ($mode -ne $script:LastProgressMode) { $prgMain.IsIndeterminate = $indeterminate; $script:LastProgressMode = $mode }
    if (-not $indeterminate) { $prgMain.Value = [double]$syncHash.ProgressValue }
    Complete-WorkerIfFinished; Update-LogView
    if ($script:WatchWorker -and $syncHash.WorkerState -ne 'Running' -and $syncHash.WorkerState -ne 'Idle') {
        $script:WatchWorker = $false; Show-WorkerResult
    }
})
$btnBrowseDllClient.Add_Click({ $p = Select-Dll '選擇 Microsoft.SharePoint.Client.dll'; if ($p) { $txtDllClient.Text = $p } })
$btnBrowseDllRuntime.Add_Click({ $p = Select-Dll '選擇 Microsoft.SharePoint.Client.Runtime.dll'; if ($p) { $txtDllRuntime.Text = $p } })
$btnUseLocalIsapi.Add_Click({ $txtDllClient.Text = $script:LocalClient; $txtDllRuntime.Text = $script:LocalRuntime })
$btnUseOriginalIsapi.Add_Click({ $txtDllClient.Text = $script:OriginalClient; $txtDllRuntime.Text = $script:OriginalRuntime })
$btnBrowseOutput.Add_Click({ $p = Select-Folder '選擇報表輸出資料夾' $txtOutput.Text; if ($p) { $txtOutput.Text = $p } })
$btnBrowseWhitelist.Add_Click({
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = '文字檔 (*.txt)|*.txt|所有檔案 (*.*)|*.*'
    $dlg.CheckFileExists = $true
    $dlg.Title = '選擇白名單檔案'
    if ($dlg.ShowDialog() -eq $true) { $txtWhitelist.Text = $dlg.FileName }
})
$btnClearLog.Add_Click({ $txtLog.Clear() })
$btnCancel.Add_Click({
    $syncHash.CancelRequested = $true
    $syncHash.StatusMessage = '正在取消，會在目前的 SharePoint 呼叫結束後停止...'
    $txtStatus.Text = [string]$syncHash.StatusMessage
    $btnCancel.IsEnabled = $false
    Write-LocalLog '已送出取消要求。' 'WARNING'
})
$btnStart.Add_Click({
    try {
        $sites = @(Get-TextLines $txtSites.Text)
        if ($sites.Count -eq 0 -or [string]::IsNullOrWhiteSpace($txtOutput.Text) -or [string]::IsNullOrWhiteSpace($txtDllClient.Text) -or [string]::IsNullOrWhiteSpace($txtDllRuntime.Text)) {
            throw '請填寫兩份 CSOM DLL、至少一個網站 URL，以及輸出資料夾。'
        }
        if ([string]::IsNullOrWhiteSpace($txtRegex.Text)) { throw '請填寫排除用正則表達式。' }
        try { $null = [regex]::new($txtRegex.Text) } catch { throw ('過濾正則表達式無法編譯：' + $_.Exception.Message) }
        $wlFile = $txtWhitelist.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($wlFile) -and -not $chkEmbedded.IsChecked) {
            throw '請勾選內建白名單，或選擇白名單檔案。'
        }
        $syncHash.CancelRequested = $false
        $syncHash.WorkerState = 'Running'
        $syncHash.WorkerMessage = ''
        $syncHash.ProgressValue = 0
        $syncHash.ProgressIndeterminate = $true
        $syncHash.StatusMessage = '準備開始...'
        $syncHash.Config = @{
            DllClient = $txtDllClient.Text.Trim()
            DllRuntime = $txtDllRuntime.Text.Trim()
            SiteUrls = $sites
            OutputFolder = $txtOutput.Text.Trim()
            GroupPrefix = $txtPrefix.Text
            FilterRegex = $txtRegex.Text
            WhitelistFile = $wlFile
            WhitelistText = $embeddedWhitelist
        }
        $formRoot.IsEnabled = $false; $btnStart.IsEnabled = $false; $btnCancel.IsEnabled = $true
        $script:WatchWorker = $true; $prgMain.Value = 0
        Write-LocalLog '開始匯出網站群組權限。' 'INFO'
        Start-BackgroundWorker
    } catch {
        $script:WatchWorker = $false
        $formRoot.IsEnabled = $true; $btnStart.IsEnabled = $true; $btnCancel.IsEnabled = $false
        $syncHash.WorkerState = 'Idle'; $syncHash.ProgressIndeterminate = $false
        [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法開始', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
    }
})
$window.Add_Closed({
    try { $timer.Stop() } catch {}
    $syncHash.CancelRequested = $true
    if ($script:CurrentPs) { try { $script:CurrentPs.Stop() } catch {}; try { $script:CurrentPs.Dispose() } catch {} }
    if ($script:CurrentRs) { try { $script:CurrentRs.Close() } catch {}; try { $script:CurrentRs.Dispose() } catch {} }
})
if ($env:GUI_SELFTEST -eq '1') {
    $names = [regex]::Matches($xaml, 'x:Name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($n in $names) { if ($n -like 'Tpl*') { continue }; if (-not $window.FindName($n)) { [void]$missing.Add($n) } }
    if ($missing.Count -gt 0) { throw ("缺少控制項: " + ($missing -join ', ')) }
    if (@($embeddedWhitelist -split "`r`n|`n|`r" | Where-Object { $_.Trim() -ne '' }).Count -lt 600) { throw '內建白名單數量不正確。' }
    $rs = [runspacefactory]::CreateRunspace(); $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript('return "RUNSPACE_OK"')
    $result = $ps.Invoke(); $ps.Dispose(); $rs.Dispose()
    if ([string]$result -ne 'RUNSPACE_OK') { throw 'Runspace 自我測試失敗。' }
    Write-Output 'SELFTEST_OK'; $window.Close(); return
}
$timer.Start(); $null = $window.ShowDialog()
