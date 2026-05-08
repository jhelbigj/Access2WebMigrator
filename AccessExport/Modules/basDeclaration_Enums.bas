Attribute VB_Name = "basDeclaration_Enums"
' Module     : basDeclaration_Enums
' Description:
' Procedures :
' Modified   :

'
' --------------------------------------------------
Option Explicit

'*** Enums *************************************************

Public Enum genCustomPropertyTypes
    cptBoolean = 1
    cptDate = 8
    cptNumber = 7
    cptText = 10
End Enum

Public Enum genDSNDirection
    dsnUser = gclngSQL_FETCH_FIRST_USER
    dsnSystem = gclngSQL_FETCH_FIRST_SYSTEM
End Enum

Public Enum genLocaleInfo
    liWeekdayAbb_Monday = gcLOCALE_SABBREVDAYNAME1
    liWeekdayAbb_Tuesday = gcLOCALE_SABBREVDAYNAME2
    liWeekdayAbbWeekdayAbb_Wednesday = gcLOCALE_SABBREVDAYNAME3
    liWeekdayAbb_Thursday = gcLOCALE_SABBREVDAYNAME4
    liWeekdayAbb_Friday = gcLOCALE_SABBREVDAYNAME5
    liWeekdayAbb_Saturday = gcLOCALE_SABBREVDAYNAME6
    liWeekdayAbb_Sunday = gcLOCALE_SABBREVDAYNAME7
    liWeekday_Monday = gcLOCALE_SDAYNAME1
    liWeekday_Tuesday = gcLOCALE_SDAYNAME2
    liWeekday_Wednesday = gcLOCALE_SDAYNAME3
    liWeekday_Thursday = gcLOCALE_SDAYNAME4
    liWeekday_Friday = gcLOCALE_SDAYNAME5
    liWeekday_Saturday = gcLOCALE_SDAYNAME6
    liWeekday_Sunday = gcLOCALE_SDAYNAME7
    liMonthAbb_January = gcLOCALE_SABBREVMONTHNAME1
    liMonthAbb_February = gcLOCALE_SABBREVMONTHNAME2
    liMonthAbb_March = gcLOCALE_SABBREVMONTHNAME3
    liMonthAbb_April = gcLOCALE_SABBREVMONTHNAME4
    liMonthAbb_May = gcLOCALE_SABBREVMONTHNAME5
    liMonthAbb_June = gcLOCALE_SABBREVMONTHNAME6
    liMonthAbb_July = gcLOCALE_SABBREVMONTHNAME7
    liMonthAbb_August = gcLOCALE_SABBREVMONTHNAME8
    liMonthAbb_September = gcLOCALE_SABBREVMONTHNAME9
    liMonthAbb_October = gcLOCALE_SABBREVMONTHNAME10
    liMonthAbb_November = gcLOCALE_SABBREVMONTHNAME11
    liMonthAbb_December = gcLOCALE_SABBREVMONTHNAME12
    liMonth_January = gcLOCALE_SMONTHNAME1
    liMonth_February = gcLOCALE_SMONTHNAME2
    liMonth_March = gcLOCALE_SMONTHNAME3
    liMonth_April = gcLOCALE_SMONTHNAME4
    liMonth_May = gcLOCALE_SMONTHNAME5
    liMonth_June = gcLOCALE_SMONTHNAME6
    liMonth_July = gcLOCALE_SMONTHNAME7
    liMonth_August = gcLOCALE_SMONTHNAME8
    liMonth_September = gcLOCALE_SMONTHNAME9
    liMonth_October = gcLOCALE_SMONTHNAME10
    liMonth_November = gcLOCALE_SMONTHNAME11
    liMonth_December = gcLOCALE_SMONTHNAME12
    liLanguageAbbName = gcLOCALE_SABBREVLANGNAME
    liLanguageEnglish = gcLOCALE_SENGLANGUAGE
    liLanguageLocal = gcLOCALE_SLANGUAGE
    liLanguageNative = gcLOCALE_SNATIVELANGNAME
    liCountryAbbName = gcLOCALE_SABBREVCTRYNAME
    liCountryLocal = gcLOCALE_SCOUNTRY
    liCountryEnglish = gcLOCALE_SENGCOUNTRY
    liCountryNative = gcLOCALE_SNATIVECTRYNAME
    liCurrencySymbolLocal = gcLOCALE_SCURRENCY
    liCurrencySymbolInternational = gcLOCALE_SINTLSYMBOL
    liDateSeperator = gcLOCALE_SDATE
    liDateFormatLong = gcLOCALE_SLONGDATE
    liDateFormatShort = gcLOCALE_SSHORTDATE
    liTimeSeparator = gcLOCALE_STIME
    liTimeFormat = gcLOCALE_STIMEFORMAT
    liDecimalSeparator = gcLOCALE_SDECIMAL
    liDecimalSeparatorMonetary = gcLOCALE_SMONDECIMALSEP
    liThousandSeparator = gcLOCALE_STHOUSAND
    liThousandSeparatorMonetary = gcLOCALE_SMONTHOUSANDSEP
    liDigitGrouping = gcLOCALE_SGROUPING
    liDigitGroupingMonetary = gcLOCALE_SMONGROUPING
    liListItemSeparator = gcLOCALE_SLIST
    liNumbersNative = gcLOCALE_SNATIVEDIGITS
    liSignNegative = gcLOCALE_SNEGATIVESIGN
    liSignPositive = gcLOCALE_SPOSITIVESIGN
End Enum

Public Enum genConvLinearUnits
    cuMillimeter = 10
    cuZentimeter = 11
    cuMeter = 12
    cuKilometer = 13
    cuInch = 20
    cuFoot = 21
    cuYard = 22
    cuMile = 23
End Enum

Public Enum genConvVolumeUnits
    cuMilliliter = 10
    cuZentiliter = 11
    cuLiter = 12
    cuHektoliter = 13
    cuOunceUS = 20
    cuPintUS = 21
    cuQuartUS = 22
    cuGallonUS = 23
End Enum

Public Enum genFindFileProcedure
    ffpStandard = 0
    ffpAPI = 1
    ffpOffice = 2
End Enum

Public Enum genWindowsColorValues
    wcvScrollbar = -2147483648#
    wcvBackground = -2147483647
    wcvActiveCaption = -2147483646
    wcvInactiveCaption = -2147483645
    wcvMenu = -2147483644
    wcvWindow = -2147483643
    wcvWindowFrame = -2147483642
    wcvMenuText = -2147483641
    wcvWindowText = -2147483640
    wcvCaptionText = -2147483639
    wcvActiveBorder = -2147483638
    wcvInactiveBorder = -2147483637
    wcvAppWorkspace = -2147483636
    wcvHighlight = -2147483635
    wcvHighlightText = -2147483634
    wcvButtonFace = -2147483633
    wcvButtonShadow = -2147483632
    wcvGrayText = -2147483631
    wcvButtonText = -2147483630
    wcvInactiveCaptionText = -2147483629
    wcvButtonHighlight = -2147483628
    wcvThreedDarkShadow = -2147483627
    wcvThreedLightShadow = -2147483626
    wcvInfoText = -2147483625
    wcvInfoBackground = -2147483624
End Enum

Public Enum genWindowVisibility
    wvHide = &H80
    wvShow = &H40
End Enum

Public Enum genWindowAxis
    saVertical = 0
    saHorizontal = 1
End Enum

Public Enum genRoundTime
    rt05 = 5
    rt10 = 10
    rt15 = 15
    rt20 = 20
    rt30 = 30
End Enum

Public Enum genDateFormat
    dfGerman = 0
    dfAmerican = 1
End Enum

Public Enum genFileOperations
    foMove = &H1
    foCopy = &H2
    foDelete = &H3
    foRename = &H4
End Enum

Public Enum genFileOperationFlags
    fofMultiDestFiles = &H1
    fofConfirmMouse = &H2
    fofSilent = &H4
    fofRenameOnCollision = &H8
    fofNoConfirmation = &H10
    fofWantMappingHandle = &H20
    fofCreateProcessDialog = &H0
    fofAllowUndo = &H40
    fofFilesOnly = &H80
    fofSimpleProgress = &H100
    fofNoConfirmMakeDir = &H200
End Enum

Public Enum genWindowState
    wsNormal = gcSW_SHOWNORMAL
    wsMinimized = gcSW_SHOWMINIMIZED
    wsMaximized = gcSW_SHOWMAXIMIZED
    wsMinNoActive = gcSW_SHOWMINNOACTIVE
    wsNA = gcSW_SHOWNA
    wsDefault = gcSW_SHOWDEFAULT
End Enum

Public Enum genShellExecuteOperation
    shoOpen = 0
    shoExplore = 1
    shoFind = 2
    shoPrint = 3
End Enum

Public Enum genCapsNum
    cnCapsLock = gcVK_CAPITAL
    cnNumLock = gcVK_NUMLOCK
End Enum

Public Enum genCapsNumState
    cnsOn = 1
    cnsOff = 0
End Enum

Public Enum genCursorType
    ctAppStarting = gcIDC_APPSTARTING
    ctArrow = gcIDC_ARROW
    ctNormal = gcIDC_ARROW
    ctCross = gcIDC_CROSS
    ctIBeam = gcIDC_IBEAM
    ctIcon = gcIDC_ICON
    ctNo = gcIDC_NO
    ctSize = gcIDC_SIZE
    ctSizeAll = gcIDC_SIZEALL
    ctSizeNESW = gcIDC_SIZENESW
    ctSiteNS = gcIDC_SIZENS
    ctSizeNWSE = gcIDC_SIZENWSE
    ctSizeWE = gcIDC_SIZEWE
    ctUpArrow = gcIDC_UPARROW
    ctWait = gcIDC_WAIT
    ctHand = gcIDC_HAND
End Enum

Public Enum genSpecialFolders
    spControlPanel = gCSIDL_CONTROLS
    spCookies = gCSIDL_COOKIES
    spCommonAdminTools = gCSIDL_COMMON_ADMINTOOLS
    spCommonAltStartup = gCSIDL_COMMON_ALTSTARTUP
    spCommonAppData = gCSIDL_COMMON_APPDATA
    spCommonDesktopDirectory = gCSIDL_COMMON_DESKTOPDIRECTORY
    spCommonDocuments = gCSIDL_COMMON_DOCUMENTS
    spCommonFavorites = gCSIDL_COMMON_FAVORITES
    spCommonMusic = gCSIDL_COMMON_MUSIC
    spCommonPictures = gCSIDL_COMMON_PICTURES
    spCommonPrograms = gCSIDL_COMMON_PROGRAMS
    spCommonStartmenu = gCSIDL_COMMON_STARTMENU
    spCommonStartup = gCSIDL_COMMON_STARTUP
    spCommonTemplates = gCSIDL_COMMON_TEMPLATES
    spCommonVideo = gCSIDL_COMMON_VIDEO
    spDesktopUser = gCSIDL_DESKTOP
    spDesktopDir = gCSIDL_DESKTOPDIRECTORY
    spFavorites = gCSIDL_FAVORITES
    spFonts = gCSIDL_FONTS
    spHistory = gCSIDL_HISTORY
    spInternetCache = gCSIDL_INTERNET_CACHE
    spInternetVirtualFolder = gCSIDL_INTERNET
    spMyComputerDrives = gCSIDL_DRIVES
    spMyDocuments = gCSIDL_PERSONAL
    spNetworkRoot = gCSIDL_NETWORK
    spNetHood = gCSIDL_NETHOOD
    spPrinters = gCSIDL_PRINTERS
    spPrintHood = gCSIDL_PRINTHOOD
    spStartMenuPrograms = gCSIDL_PROGRAMS
    spRecent = gCSIDL_RECENT
    spRecycleBin = gCSIDL_BITBUCKET
    spSendTo = gCSIDL_SENDTO
    spStartMenu = gCSIDL_STARTMENU
    spStartup = gCSIDL_STARTUP
    spTemplates = gCSIDL_TEMPLATES
End Enum

Public Enum genRGBParts
    rgbRed = 1
    rgbGreen = 2
    rgbBlue = 3
End Enum

Public Enum genBrowseForFolderFlags
    bffReturnOnlyFSDirs = gclngBIF_RETURNONLYFSDIRS
    bffDontGoBelowDomain = gclngBIF_DONTGOBELOWDOMAIN
    bffStatusText = gclngBIF_STATUSTEXT
    bffReturnFSAncestors = gclngBIF_RETURNFSANCESTORS
    bffEditBox = gclngBIF_EDITBOX
    bffValidate = gclngBIF_VALIDATE
    'bffUseNewUI = BIF_USENEWUI
    bffBrowseForComputer = gclngBIF_BROWSEFORCOMPUTER
    bffBrowseForPrinter = gclngBIF_BROWSEFORPRINTER
    bffIncludeFiles = gclngBIF_BROWSEINCLUDEFILES
End Enum

Public Enum genDBStartProperties
    dbspAllowBreakIntoCode = 1
    dbspAllowBuiltinToolbars = 2
    dbspAllowBypassKey = 3
    dbspAllowFullMenus = 4
    dbspAllowShortcutMenus = 5
    dbspAllowToolbarChanges = 6
    dbspAppIcon = 7
    dbspConfirmActionQueries = 8
    dbspConfirmRecordChanges = 9
    dbspStartupForm = 10
    dbspStartupMenubar = 11
    dbspStartupShowDBWindow = 12
    dbspStartupShowStatusbar = 13
    dbspStartupShortcutMenuBar = 14
    dbspUseAppIconForFrmRpt = 15
End Enum

Public Enum genDriveTypes
    dtCDROM = gcDRIVE_CDROM
    dtFixed = gcDRIVE_FIXED
    dtRAMDisk = gcDRIVE_RAMDISK
    dtRemote = gcDRIVE_REMOTE
    dtRemovable = gcDRIVE_REMOVABLE
End Enum

Public Enum genFillDirection
    fdRight = 0
    fdLeft = 1
End Enum

Public Enum genGermanHolidays
    ghNeujahr = 0
    ghHeiligeDreiKönige = 1
    ghRosenmontag = 2
    ghAschermittwoch = 3
    ghValentinstag = 4
    ghKarfreitag = 5
    ghOstersonntag = 6
    ghOstermontag = 7
    ghWeißerSonntag = 8
    ghTagDerArbeit = 9
    ghChristiHimmelfahrt = 10
    ghMuttertag = 11
    ghPfingstsonntag = 12
    ghPfingstmontag = 13
    ghFronleichnam = 14
    ghMariaHimmelfahrt = 15
    ghTagDerDeutschenEinheit = 16
    ghReformationstag = 17
    ghAllerheiligen = 18
    ghBußUndBettag = 19
    gh1Advent = 20
    gh2Advent = 21
    gh3Advent = 22
    gh4Advent = 23
    ghHeiligabend = 24
    gh1Weihnachtsfeiertag = 25
    gh2Weihnachtsfeiertag = 26
    ghSilvester = 27
End Enum

Public Enum genDBContainers
    dbcDataAccessPages = 0
    dbcDatabases = 1
    dbcForms = 2
    dbcModules = 3
    dbcRelationships = 4
    dbcReports = 5
    dbcScripts = 6
    dbcSysRel = 7
    dbcTables = 8
End Enum

Public Enum genServerType
    svtWorkstation = gcSV_TYPE_WORKSTATION
    svtServer = gcSV_TYPE_SERVER
    svtSQLServer = gcSV_TYPE_SQLSERVER
    svtDomainController = gcSV_TYPE_DOMAIN_ctl
    svtDomainBackupController = gcSV_TYPE_DOMAIN_BAKctl
    svtTimeSource = gcSV_TYPE_TIMESOURCE
    svtAFP = gcSV_TYPE_AFP
    svtNovell = gcSV_TYPE_NOVELL
    svtDomainMember = gcSV_TYPE_DOMAIN_MEMBER
    svtLocalListOnly = gcSV_TYPE_LOCAL_LIST_ONLY
    svtPrint = gcSV_TYPE_PRINT
    svtDialin = gcSV_TYPE_DIALIN
    svtXenixServer = gcSV_TYPE_XENIX_SERVER
    svtMFPN = gcSV_TYPE_MFPN
    svtNT = gcSV_TYPE_NT
    svtWFW = gcSV_TYPE_WFW
    svtServerNT = gcSV_TYPE_SERVER_NT
    svtPotentialBrowser = gcSV_TYPE_POTENTIAL_BROWSER
    svtBackupBrowser = gcSV_TYPE_BACKUP_BROWSER
    svtMasterBrowser = gcSV_TYPE_MASTER_BROWSER
    svtDomainMaster = gcSV_TYPE_DOMAIN_MASTER
    svtDomainEnum = gcSV_TYPE_DOMAIN_ENUM
    svtWindows = gcSV_TYPE_WINDOWS
    svtAll = gcSV_TYPE_ALL
End Enum

Public Enum genTimeFormatType
    tftMilliseconds = 0
    tftSeconds = 1
    tftMin = 2
    tftMillisecondsList = 3
    tftNumber = 4
End Enum

Public Enum genRegistryClasses
    rcClassesRoot = gcHKEY_CLASSES_ROOT
    rcCurrentUser = gcHKEY_CURRENT_USER
    rcLocalMachine = gcHKEY_LOCAL_MACHINE
    rcUsers = gcHKEY_USERS
    rcDynData = gcHKEY_DYN_DATA
End Enum

Public Enum genRegistryValueTypes
    rvtSZ = gcREG_SZ
    rvtExpandSZ = gcREG_EXPAND_SZ
    rvtBinary = gcREG_BINARY
    rvtDWord = gcREG_DWORD
    rvtDWordLittleEndian = gcREG_DWORD_LITTLE_ENDIAN
    rvtDWordBigEndian = gcREG_DWORD_BIG_ENDIAN
    rvtMultiSZ = gcREG_MULTI_SZ
End Enum

Public Enum genDataAccessType
    datUseDAO = 0
    datUseADO = 1
End Enum



