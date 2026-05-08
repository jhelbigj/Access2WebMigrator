Attribute VB_Name = "basDeclaration_Types"
' Module     : basDeclaration_Types
' Description:
' Procedures :
' Modified   :

'
' --------------------------------------------------
Option Explicit

'*** Types *************************************************

Public Type gtypTpRect
    lngLeft As Long
    lngTop As Long
    lngRight As Long
    lngBottom As Long
End Type

Public Type gtypTpDriveInfo
    lngSectors As Long
    lngBytesPerSector As Long
    lngFreeClusters As Long
    lngTotalClusters As Long
    lngSpaceFree As Long
    lngSpaceUsed As Long
    lngSpaceTotal As Long
End Type

Public Type gtypTpDriveInfoEx
    strDriveLetter As String
    strDriveType As String
    strSerialNumber As String
    strFileSystem As String
    bolCompressed As Boolean
    lngSectorsPerCluster As Long
    lngBytesPerSector As Long
    lngFreeClusters As Long
    lngTotalClusters As Long
    dblSpaceFreeBytes As Double
    dblSpaceUsedBytes As Double
    dblSpaceTotalBytes As Double
    strSpaceFree As String
    strSpaceUsed As String
    strSpaceTotal As String
End Type

Public Type gtypTpMemoryStatus
    lngLenght As Long
    lngMemoryLoad As Long
    lngTotalPhys As Long
    lngAvailPhys As Long
    lngTotalPageFile As Long
    lngAvailPageFile As Long
    lngTotalVirtual As Long
    lngAvailVirtual As Long
End Type

Public Type gtypTpMemoryInfo
    strTotalPhys As String
    strAvailPhys As String
    strFreePhys As String
    strTotalVirtual As String
    strAvailVirtual As String
    strTotalPageFile As String
    strAvailPageFile As String
End Type

Public Type gtypUID
    lngData1 As Long
    intData2 As Integer
    intData3 As Integer
    bytData4(7) As Byte
End Type

Public Type gtypTpSHFileOperation
    hwnd As Long
    wFunc As Long
    pFrom As String
    pTo As String
    fFlags As Long
    fAnyOperationsAborted As Boolean
    hNameMappings As Long
    lpszProgressTitle As String
End Type

Public Type gtypTpShellExecuteInfo
    cbSize           As Long
    fMask            As Long
    hwnd             As Long
    lpVerb           As String
    lpFile           As String
    lpParameters     As String
    lpDirectory      As String
    nShow            As Long
    hInstApp         As Long
    lpIDList         As Long
    lpClass          As String
    hkeyClass        As Long
    dwHotKey         As Long
    hicon            As Long
    hProcess         As Long
End Type

Public Type gtypTpKeyboardBytes
    kbByte(0 To 255) As Byte
End Type

Public Type gtypTpPointAPI
    lngX As Long
    lngY As Long
End Type

Public Type gtypTpMessage
    hwnd As Long
    message As Long
    wParam As Long
    lParam As Long
    time As Long
    PT As gtypTpPointAPI
End Type

Public Type gtypTpRASEntryName
    lngSize As Long
    bytEntryName(gcintRAS_MAXENTRYNAME) As Byte
End Type

Public Type gtypTpShortItemId
    cb As Long
    abID As Byte
End Type

Public Type gtypTpItemIDList
    mkid As gtypTpShortItemId
End Type

Public Type gtypTpRGB
    bytR As Byte
    bytG As Byte
    bytB As Byte
End Type

Public Type gtypTpSystemTime
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Public Type gtypTpFileTime
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Public Type gtypTpOpenFile
    cBytes As Byte
    fFixedDisk As Byte
    nErrCode As Integer
    Reserved1 As Integer
    Reserved2 As Integer
    szPathName(128) As Byte
End Type

Public Type gtypTpWin32FindData
    dwFileAttributes As Long
    ftCreationTime As gtypTpFileTime
    ftLastAccessTime As gtypTpFileTime
    ftLastWriteTime As gtypTpFileTime
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cstrFileName As String * 512
    cAlternate As String * 14
End Type

Public Type gtypTpFileInfo
    wLength As Integer
    wValueLength As Integer
    szKey As String * 16
    dwSignature As Long
    dwStrucVersion As Long
    dwFileVersionMS As Long
    dwFileVersionLS As Long
End Type

Public Type gtypTpFileVersionInfo
    strVersionNr As String
    strFileType As String
    strCopyrightInfo As String
    strFileDesc As String
End Type

Public Type gtypTpFileAttributes
    strFolder As String
    strName As String
    strVersion As String
    datDate As Date
    dblLenght As Double
End Type

Public Type gtypTpDLLVersionInfo
    cbSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformID As Long
End Type

Public Type gtypTpColorStructure
    lStructSize As Long
    hwnd As Long
    hInstance As Long
    rgbResult As Long
    lpCustColors As String
    flags As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Public Type gtypTpStartupInfo
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Public Type gtypTpProcessInformation
    hProcess As Long
    hThread As Long
    dwProcessID As Long
    dwThreadID As Long
End Type

Public Type gtypTpBrowseInfo
    hOwner          As Long
    pidlRoot        As Long
    pszDisplayName  As String
    lpszTitle       As String
    ulFlags         As Long
    lpCallbackProc  As Long
    lParam          As Long
    iImage          As Long
End Type

Public Type gtypTpOSVersionInfo
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformID As Long
    szCSDVersion As String * 128
End Type

Public Type gtypTpWinInfo
    strPlatform As String
    strVersion As String
    strServicePack As String
End Type

Public Type gtypTpODBCInfo
    strDSN As String
    strDriver As String
End Type

Public Type gtypTpGermanHoliday
    datDate As Date
    strName As String
    bolNationwide As Boolean
    lngDay As Long
End Type

Public Type gtypTpFontInfo
    Name As String
    Weight As Integer
    Height As Integer
    UnderLine As Boolean
    Italic As Boolean
    color As Long
End Type

Public Type gtypTpLogFont
    lfHeight As Long
    lfWidth As Long
    lfEscapement As Long
    lfOrientation As Long
    lfWeight As Long
    lfItalic As Byte
    lfUnderline As Byte
    lfStrikeOut As Byte
    lfCharSet As Byte
    lfOutPrecision As Byte
    lfClipPrecision As Byte
    lfQuality As Byte
    lfPitchAndFamily As Byte
    lfFaceName(32) As Byte
End Type

Public Type gtypTpFontStruc
    lStructSize As Long
    hwnd As Long
    hdc As Long
    lptpLogFont As Long
    iPointSize As Long
    flags As Long
    rgbColors As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
    hInstance As Long
    lpszStyle As String
    nFontType As Integer
    MISSING_ALIGNMENT As Integer
    nSizeMin As Long
    nSizeMax As Long
End Type

Public Type gtypTpTimeZoneInformation
    Bias As Long
    StandardName(0 To 63) As Byte
    StandardDate As gtypTpSystemTime
    StandardBias As Long
    DaylightName(0 To 63) As Byte
    DaylightDate As gtypTpSystemTime
    DaylightBias As Long
End Type

Public Type gtypTpFixedFileInfo
    dwSignature As Long
    dwStrucVersion As Long
    dwFileVersionMS As Long
    dwFileVersionLS As Long
    dwProductVersionMS As Long
    dwProductVersionLS As Long
    dwFileFlagsMask As Long
    dwFileFlags As Long
    dwFileOS As Long
    dwFileType As Long
    dwFileSubtype As Long
    dwFileDateMS As Long
    dwFileDateLS As Long
End Type

Public Type gtypTpContactInfo
    ciName As String
    ciCompany As String
    ciEMail As String
End Type

Public Type gtypTpDBObjectInfo
    doiName As String
    doiDescription As String
End Type

Public Type gtypTpLinkInformation
    strURL As String
    strText As String
End Type

Public Type gtypTpSecurityAttributes
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Boolean
End Type

Public Type gtypTpWSAData
    intVersion      As Integer
    intHighVersion  As Integer
    bytDescription(0 To 256) As Byte
    bytSystemStatus(0 To 128) As Byte
    intMaxSockets   As Integer
    intMaxUDPDG     As Integer
    lngVendorInfo  As Long
End Type

Public Type gtypTpHostEnt
    lngName As Long
    lngAliases As Long
    intAddrType As Integer
    intLen As Integer
    lngAddrList As Long
End Type

Public Type gtypTpWkStInfo100
    lngPlatformId As Long
    lngComputername As Long
    lngLanGroup As Long
    lngVerMajor As Long
    lngVerMinor As Long
End Type

Public Type gtypTpServerInfo100
    lngPlatformId As Long
    lngServername As Long
End Type

Public Type gtypTpServerInfo101
    lngPlatformId As Long
    lngPtrName As Long
    lngVerMajor As Long
    lngVerMinor As Long
    lngType As Long
    lngPtrComment As Long
End Type

Public Type gtypTpICMPOptions
    bytTTL As Byte
    bytTos As Byte
    bytFlags As Byte
    bytOptionsSize As Byte
    lngOptionsData As Long
End Type

Public Type gtypTpICMPEchoReply
    bytAddress(0 To 3) As Byte
    lngStatus As Long
    lngRoundTripTime As Long
    intDataSize As Integer
    intReserved As Integer
    lngDataPointer As Long
    typOptions As gtypTpICMPOptions
    strData As String * 250
End Type



