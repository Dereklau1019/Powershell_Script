# ==================================================================================
# 腳本名稱：Export_SP2013_GroupPermission_掃瞄及輸出.ps1 
# 版本：1.1 (新增成員白名單過濾功能)
# ==================================================================================

# 1. 載入 CSOM 組件
$dllPaths = @(
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.dll",
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.Runtime.dll"
)
foreach ($path in $dllPaths) {
    if (Test-Path $path) { Add-Type -Path $path }
}

# 2. 參數設定與白名單定義
$siteUrls = @("http://ishare02.mtr.com.hk/s/cop/env")
$outputFolder = "D:\PI2023036\SiteGroupPermission"
$groupNamePerfix = "CWP_s_cop_env_"

# --- 白名單名單 (只保留出現在此名單中的用戶) ---
$validUsersArray = @(
    "LEECHRIS", "DKKLAI", "FALCONLE", "LEUNGKHO", "JACOBLI", "HILBERT", "N053248", "JOEWONG", 
    "TWCWONG", "N053569", "DARRENWU", "MKMHO", "LTKOON", "JKFLEE", "LKPLEE", "TFLO", "NYHNG", 
    "STWSO", "KTKYIU", "WAIKUEN", "MICHAELA", "LAMALVIN", "BILLYLO", "MCKWAN", "WILFREDY", 
    "EPSUSR03", "EPSUSR04", "SIMSUSR01", "SIMSUSR02", "SIMSUSR03", "MLHUI", "EVANLAU", "WYCHAK", 
    "BRIANCKK", "N052081", "YINGCHAN", "AA50679", "JCCCHAN", "JSHCHAN", "RCHCHAN", "STEVCHAN", 
    "CHANVIVI", "KENCHAU", "LEOCHAU", "AVERICLP", "CHENGD", "IANCHENG", "PAKCHENG", "KWOKS", 
    "A807898", "N053789", "BRIANCKF", "CHYCC", "AD51705", "KARINC", "AA50687", "MINGKAIC", 
    "PHOEBEKY", "RONALDC", "STEPCSF", "MEGCHIA", "CHERRYPS", "N008406", "A705216", "KENNETHC", 
    "VCHOW", "WINCYC", "ACLCHUNG", "AILEENC", "ECHUNG", "RINGOCKW", "SCLCHUNG", "SMSCHUNG", 
    "STANLEYF", "ZOEF", "AD51231", "HKFUNG", "GEORGEF", "IVANFKL", "SHH", "STHHA", "AD51989", 
    "LONGMAN", "SIMONHKM", "GPHHUI", "JOHNCMH", "TOTOHUI", "RIEONG", "AJOHNSON", "DOLLYKAN", 
    "ABBYKONG", "STEPK", "OWENKWAN", "VARGASK", "ANNIEK", "CCKWOK", "JULIANK", "TOBYKWOK", 
    "VIENNAKT", "KWONGSF", "LAICF", "AARONLAM", "HSHLAM", "LINGLAM", "TIMLTS", "YCSLAM", 
    "ALANLAU", "BECKILAU", "CYRUSHO", "CHIHOLAU", "FENWICK", "WAILAU", "LAWHT", "CATHYLEE", 
    "CWLEE", "DIXONLEE", "JOEYLYK", "MICKYLEE", "LEEREX", "AHSLEUNG", "N053580", "CHFLEUNG", 
    "JKCLEUNG", "KARENLKL", "MKYLEUNG", "PMFLEUNG", "TIMLEUNG", "VICKYLCW", "LIHARRY", "HKLI", 
    "MYLI", "TTKLIN", "ALEXLIU", "NELSONCW", "CLOGRONO", "JLO", "VLOKAVIR", "KHLO", "CYLO", 
    "EVAMA", "CHERRYM", "CHRISMAK", "MACMKEL", "AA50548", "POLLYMOK", "SAMUEL", "MMFNG", 
    "VHHNG", "MICHAELP", "PHUTAK", "EDDIESIO", "CWSIT", "JOESIT", "CKWSIU", "GNMSO", "AD51200", 
    "VSSM", "CSSTAI", "TDARREN", "PMTANG", "KSTANG", "VICKITWK", "WKLTANG", "AA50059", "SAMTO", 
    "EVATST", "HTSANG", "IPMTSANG", "BRIANTSE", "ANDYTTON", "CSWTSUI", "FIONATS", "AD51043", 
    "AD50971", "JORGE", "AA50720", "WAITYAN", "GARYWAN", "WSTEPHEN", "WILSONYP", "ELLENYK", 
    "FRANKWCF", "HELENWHL", "KPFWONG", "LEWISW", "STCWONG", "WONGTI", "VWYWONG", "WAITATW", 
    "YANJWONG", "JASONWOO", "KELVINW", "FANWOO", "WUPAKK", "N053405", "BYFYAU", "SLYEUNG", 
    "YEUNGYW", "DAISYYPS", "EKWYUEN", "JKFYUEN", "KKHYU", "KKYUNG", "PCYU", "TINA", "N052990", 
    "SAMWKS", "CBUT", "N008786", "CHINCH", "A407671", "SMCHIU", "AD50906", "AA51225", "RICKYCHU", 
    "CLARKJY", "N052238", "WWFUNG", "RHUNG", "FKKO", "AOYLEUNG", "CALVINKP", "PAULLI", "KSSO", 
    "CHUNMAN", "BILLTANG", "AD51055", "SHARONT", "KWTSUI", "N052102", "N053699", "VICYIP", 
    "N051975", "RCWLEUNG", "SHMLEUNG", "MARGARETN", "JACKSONW", "AA50908", "CPBEN", "DENISEC", 
    "PHOEBEC", "SARAC", "TCYCHAN", "N008101", "N052189", "KENNYHO", "KANEHUAN", "KHHUI", 
    "IONGKK", "SIMONKAN", "AD51119", "KKWKWONG", "HCLLAI", "LAIRICO", "LLWRLAI", "TLAI", 
    "LCYLAM", "KKLLAM", "KEVINLAM", "YANMING", "LCFUNG", "PMPLAU", "GRACELWM", "KWKLEUNG", 
    "KIMLOY", "LEUNGSS", "LEUNGKC", "N008076", "N008075", "N053147", "KEITHNG", "PAUCL", 
    "TPOP", "AD51229", "N053797", "JOESHUM", "SIURYAN", "TKSSO", "JLLTAN", "CHARLIET", 
    "TSANGWM", "CKTSEKT", "AD50918", "COWONG", "EVAW", "KMKELVIN", "LEWISCK", "NWONG", 
    "N053849", "AA51880", "IVANYU", "SCYUNG", "ANGUSCPL", "N052285", "DEREKMKH", "DKHCHAM", 
    "HOSUMC", "JSKCHAN", "N053292", "CWYCHAN", "CHILARIE", "HOCHUAN", "DAVECKH", "DAVISCLM", 
    "VALIANC", "YHCHONG", "AMYCHOW", "MATTHEWC", "YTFUNG", "BILLYHO", "HJASMINE", "DARWIN", 
    "VICTORIA", "AYMKAN", "N052074", "AD50939", "IVANKWAN", "DKWOK", "FREDKWOK", "JASONKTC", 
    "IVANLWS", "RONLAM", "HUNGLAM", "KAIWAIL", "LAWCHIF", "SHLAW", "THOMASLT", "DONLKY", 
    "JOSLEE", "MWMLEE", "ROYLEE", "EKWLEUNG", "LWAIKIT", "VWYLEUNG", "EDANLI", "JACKYM", 
    "LAINO", "N053104", "MOKJIMMY", "ENGAI", "NGYUMAN", "DNWH", "NGNEIL", "NGSAMUEL", "RQSHI", 
    "ANGUSSO", "N052145", "RALPHTAM", "ANGUSLI", "MTCF", "TCHTSE", "KKKTSE", "TIMMINST", 
    "TSUICKIN", "ALANTCK", "SKHWONG", "FWUN", "AA50684", "FUNGYUEN", "TOMMYCTF", "STEVENKL", 
    "ERICCSK", "N052195", "AD51040", "JACKSONC", "FWC", "KIRSTENL", "CHEUKKIU", "LOUISL", 
    "LEEVIN", "SIUCHILI", "MYLIU", "SHADOWNG", "WYSIN", "VSHTO", "CTYWONG", "DKCYIM", "CANDY", 
    "CHMCHAN", "CHANCM", "YATSHING", "AKHCHENG", "WCHY", "ERICCHM", "TOMMYC", "FONGCK", 
    "WILSONWC", "TCSHUI", "KSKAN", "WSCKWAN", "DUNCANL", "LAMHW", "KHKLAU", "EMMALSK", 
    "KKSLI", "TRACYLCT", "SHINGNG", "JKMNG", "KAYANNG", "LEANNE", "TSEERIYL", "AD50658", 
    "KELVINKH", "PCYWONG", "SCYWONG", "WULESLEY", "IWYYEUNG", "TOMMYYIP", "CWYHON", "JACKIEYY", 
    "DILYSBUT", "PENNIEC", "MANCHEN", "CEUNICE", "FANDYCH", "AA50694", "HELLAS", "WTCHU", 
    "SCFHO", "AA50478", "GCHKWOK", "N007943", "HAUKINGL", "DORIS", "LEUNGPS", "LCYRUS", 
    "N053743", "JSWLI", "JOEYLO", "RICKYLOWE", "KYM", "HELENN", "ALEXNG", "DANIELNG", 
    "PANLUNG", "KTTAM", "YMTANG", "KENTT", "HKTSUI", "EVELYNW", "APWANG", "ANDERSCW", 
    "N053856", "LOGANWKW", "WONGR", "THYWONG", "WFWONG", "LAWTYYAM", "JOHNYEE", "APRIL", 
    "CKYICK", "KEITHYIM", "EDENYIP", "KLCHUNG", "CLHCHOW", "CATHYCKY", "BENSONW", "WILSONCK", 
    "TONYTY", "MKELVIN", "ALISONTY", "WPTAM10", "CALVINAY", "JOYCEWS", "LEONCSL", "YTPCHAN", 
    "YKLCHAN", "CLKCHAU", "ANSONCTC", "FFCHI", "WTCHONG", "DAISYLAW", "TERRYLAW", "AUGLEE", 
    "JANETLTY", "KAHOLEU", "LEUNGQKL", "ANGELLUN", "BENLUNHB", "BENNYNG", "ROYPONG", 
    "TERRYSIT", "ANSONSIU", "LENZTANG", "PHTANG", "KLYTO", "HWTSANG", "MYTTSANG", "JKHTSE", 
    "LEOTSOI", "ALANWONG", "HENRYW", "MWCWONG", "LHLEUNG", "ITWWONG", "AA50851", "IVANFONG", 
    "A806174", "CHANCYIU", "FWYCHAN", "HPCHAN", "A707552", "KINSHAN", "CLPCHAN", "PAULCTL", 
    "RCMCHAN", "TSZKIN", "WHYCHAN", "CWTWILL", "CHINWAN", "JOHANHT", "RICCHENG", "CMCHEUNG", 
    "HONKUENC", "TKCC", "CTZEKIN", "WKCHIK", "KWCHIU2", "CHONGCH", "AD51293", "JACKCHOW", 
    "MINGYIN", "TOMAXCYK", "CHUIKS", "FONGWY", "CHIHOFU", "FKFFUNG", "HOELAINE", "ELVINHO", 
    "IHNHO", "PYHSU", "WCKKAN", "CHKONG", "KWANSAM", "YWKWAN", "LOUISLAI", "KTERRYLI", 
    "KWLAM2", "YKLAM", "LAUCHIK", "DICKYLAU", "CARRIELE", "KHKLEE", "N052667", "BRYANL", 
    "GARYLSW", "LEUNGHC", "DORISL", "MATLI", "LIMANHO", "ANDREWLIN", "BETTINA", "N053427", 
    "MAHS", "YCNEE", "AWNNG", "NGNICK", "SWNIEN", "JERRYS", "ISASIN", "SNSSIU", "VWTSO", 
    "ANGIETAI", "YSTAM", "WTTANG", "RYANTANG", "TONYTANG", "JYHTUNG", "ANSONWAN", "CHITANW", 
    "CHIKITW", "WHOLAM", "LOUISWYF", "MIKEWONG", "WTERENCE", "N052458", "HCWU2", "N053524", 
    "N053177", "WKWYIP", "AD51716", "ECHOCHAN", "HEIDIHY", "AA50899", "KEN123", "MARYCHAN", 
    "TAKWAI", "CHENGKL", "WCHENG", "CKC", "TONYCHU", "WYCHU", "ALEXFUNG", "A007804", "BHO", 
    "DOROTHY", "AD51277", "GRACEKEI", "SK", "AD51002", "ANDYLAM", "N052241", "JOYCELAU", 
    "AD50945", "AD51048", "N053853", "KITYINGL", "MARCOLI", "AD51107", "KONGLO", "FLORALO", 
    "POLLYLUI", "AA50061", "A707841", "AD50772", "N053591", "THOMASNG", "A807346", "POKT", 
    "CYSHEK", "FFYSHUM", "YUKWAI", "KTW", "JACKYW", "NELSONWW", "RUDYWONG", "YHYANG", 
    "JESSYAN", "ANITAY", "KATIEY", "ROYYUE", "KHEDWARD", "SHAWONG", "SSKMADM_S", "RYANLI", 
    "CCRYSTAL", "KKITCHAN", "YYWCHAN", "HMCHAU", "A552005", "SAMC", "EDDIECCH"
)

# 使用 HashSet 提升搜索效能 (無視大小寫)
$validUsersSet = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)
foreach ($user in $validUsersArray) { [void]$validUsersSet.Add($user) }

# 過濾正則表達式 (用於排除 SID 或 DKCRC 帳號)
$filterRegex = "(?:c:0\+\.w\|s-1-5-\d+(?:-\d+){1,14}|DKCRC\\[^;]+)"
# ==================================================================================
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"

if (!(Test-Path $outputFolder)) { New-Item -ItemType Directory -Path $outputFolder | Out-Null }

# 3. 核心功能函數
function Get-GroupsAndMembersOptimized {
    param($webUrl, $csvPath)

    try {
        Write-Host "`nWebsite being processed: $webUrl" -ForegroundColor Cyan
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($webUrl)
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

        $web = $ctx.Web
        $ctx.Load($web)
        $ctx.Load($web.SiteGroups)
        $ctx.Load($web.RoleAssignments)
        $ctx.ExecuteQuery()

        # Load group users
        foreach ($group in $web.SiteGroups) {
            $ctx.Load($group.Users)
            $ctx.ExecuteQuery()
        }

        # Load role bindings
        foreach ($ra in $web.RoleAssignments) {
            $ctx.Load($ra.RoleDefinitionBindings)
        }
        $ctx.ExecuteQuery()

        $results = New-Object System.Collections.Generic.List[PSObject]

        foreach ($group in $web.SiteGroups) {
            
            # --- A. 原始成員提取與白名單過濾 ---
            $memberNames = "<Empty>"
            $filteredMemberNames = "<Empty>"

            if ($group.Users.Count -gt 0) {
                # 原始清單：僅移除前綴
                $memberNames = ($group.Users | ForEach-Object { 
                        $_.LoginName.Replace("MTRCORP\", "").Replace("i:0#.w|mtrcorp\", "") 
                    }) -join "; "

                # 過濾清單：1. 移除前綴 2. 排除正則匹配 3. 必須在白名單 Array 中
                $filteredList = New-Object System.Collections.Generic.List[string]
                foreach ($u in $group.Users) {
                    $login = $u.LoginName.Replace("MTRCORP\", "").Replace("i:0#.w|mtrcorp\", "")
                    
                    # 檢查是否符合正則排除條件 且 存在於白名單中
                    if ($login -notmatch $filterRegex -and $validUsersSet.Contains($login)) {
                        $filteredList.Add($login)
                    }
                }

                if ($filteredList.Count -gt 0) {
                    $filteredMemberNames = $filteredList -join "; "
                }
            }
            
            # --- C. 匹配權限等級 ---
            $permissionStr = "<No Direct Permissions>"
            $matchedAssignment = $web.RoleAssignments | Where-Object { $_.Member.Id -eq $group.Id }
            if ($null -ne $matchedAssignment) {
                $permissionStr = ($matchedAssignment.RoleDefinitionBindings | ForEach-Object { $_.Name }) -join "; "
            }

            # --- D. 封裝結果 ---
            $results.Add([PSCustomObject]@{
                    "Source Group Name"        = $group.Title
                    "Create NAS AD Group Name" = $groupNamePerfix + $group.Title
                    "Filtered Member"          = $filteredMemberNames  # 已清除 SID/DKCRC 並只保留白名單成員
                    "Member List"              = $memberNames          # 僅移除前綴，保留所有成員
                    "Group Description"        = $group.Description
                    "Permission Level"         = $permissionStr
                    "Hidden Group"             = $group.IsHiddenInUI
                    "Source Site URL"          = $web.Url
                    "Source Site Title"        = $web.Title
                    "Export DateTime"          = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                })
        }

        # 4. 寫入 CSV
        if ($results.Count -gt 0) {
            $results | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Force
            Write-Host "✅ Success: $webUrl (Found $($results.Count) groups)" -ForegroundColor Green
        }
        else {
            Write-Host "⚠️ No groups found." -ForegroundColor Yellow
        }
    }
    catch {
        Write-Host "❌ Error: $webUrl | $($_.Exception.Message)" -ForegroundColor Red
    }
    finally {
        if ($ctx) { $ctx.Dispose() }
    }
}

# 4. 執行
foreach ($siteUrl in $siteUrls) {
    $cleanSiteName = ($siteUrl.TrimEnd('/') -split "/")[-1]
    $csvFile = Join-Path $outputFolder ("Export_SiteGroupPermission_Report_${cleanSiteName}_${dateSuffix}.csv")
    Get-GroupsAndMembersOptimized -webUrl $siteUrl -csvPath $csvFile
}