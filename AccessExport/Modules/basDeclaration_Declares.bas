Attribute VB_Name = "basDeclaration_Declares"
' Module     : basDeclaration_Declares
' Description:
' Procedures :
' Modified   :

'
' --------------------------------------------------
Option Explicit

'*** Declarations ******************************************

Public Declare PtrSafe Function SQLAllocEnv Lib "ODBC32.DLL" (phenv As Long) As Integer

Public Declare PtrSafe Function SQLFreeEnv Lib "ODBC32.DLL" (ByVal henv As Long) As Integer

Public Declare PtrSafe Function SQLDataSources Lib "ODBC32.DLL" (ByVal henv As Long, ByVal fDirection As Integer, ByVal szDSN As String, ByVal cbDSNMax As Long, ByRef pcbDSN As Integer, ByVal szDescription As String, ByVal cbDescriptionMax As Integer, ByRef pcbDescription As Integer) As Integer

Public Declare PtrSafe Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String, ByVal cchData As Long) As Long

Public Declare PtrSafe Function GetUserDefaultLCID Lib "kernel32" () As Long

Public Declare PtrSafe Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long

Public Declare PtrSafe Sub GlobalMemoryStatus Lib "kernel32" (strBuffer As gtypTpMemoryStatus)

Public Declare PtrSafe Function GetLogicalDrives Lib "kernel32" () As Long

Public Declare PtrSafe Function GetLogicalDriveStrings Lib "kernel32" Alias "GetLogicalDriveStringsA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Public Declare PtrSafe Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long

Public Declare PtrSafe Function GetDiskFreeSpaceEx Lib "kernel32" Alias "GetDiskFreeSpaceExA" (ByVal lpszDirectory As String, lpFreeBytesAvailableToCaller As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Boolean

Public Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Public Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long

Public Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

Public Declare PtrSafe Function CreateProcessA Lib "kernel32" (ByVal lpApplicationName As Long, ByVal lpCommandLine As String, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, lpStartupInfo As gtypTpStartupInfo, lpProcessInformation As gtypTpProcessInformation) As Long

Public Declare PtrSafe Function CreateThread Lib "kernel32" (lpThreadAttributes As Any, ByVal dwStackSize As Long, ByVal lpStartAddress As Long, ByVal lParameter As Long, ByVal dwCreationFlags As Long, lpThreadID As Long) As Long

Public Declare PtrSafe Sub ExitThread Lib "kernel32" (ByVal dwExitCode As Long)

Public Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

Public Declare PtrSafe Function GetExitCodeThread Lib "kernel32" (ByVal hThread As Long, lpExitCode As Long) As Long

Public Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

'Public Declare Function CoCreateGuid Lib "ole32.dll" (tGuid As GUID) As Long

'Public Declare Function StringFromGUID2 Lib "ole32.dll" (tGuid As GUID, ByVal lpszString As String, ByVal lMax As Long) As Long

Public Declare PtrSafe Function GetTempFileName Lib "kernel32" Alias "GetTempFileNameA" (ByVal lpszPath As String, ByVal lpPrefixString As String, ByVal wUnique As Long, ByVal lpTempFileName As String) As Long

Public Declare PtrSafe Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Public Declare PtrSafe Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Public Declare PtrSafe Sub SHAddToRecentDocs Lib "shell32.dll" (ByVal uFlags As Long, ByVal PV As String)

Public Declare PtrSafe Sub keyboard_event Lib "user32" Alias "keybd_event" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)

Public Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

Public Declare PtrSafe Function BringWindowToTop Lib "user32.dll" (ByVal hwnd As Long) As Long

Public Declare PtrSafe Function SHFileOperation Lib "shell32.dll" Alias "SHFileOperationA" (lpFileOp As gtypTpSHFileOperation) As Long

Public Declare PtrSafe Function StrFormatByteSizeW Lib "shlwapi.dll" (ByVal qdw As Currency, szBuf As Any, ByVal uiBufSize As Long) As Long

Public Declare PtrSafe Function FindExecutable Lib "shell32.dll" Alias "FindExecutableA" (ByVal lpFile As String, ByVal lpDirectory As String, ByVal strBuffer As String) As Long

Declare PtrSafe Function GetShortPathName Lib "kernel32" Alias "GetShortPathNameA" (ByVal lpszLongPath As String, ByVal lpszShortPath As String, ByVal lBuffer As Long) As Long

Public Declare PtrSafe Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindData As gtypTpWin32FindData) As Long

'doppelt vorhanden, daher auskommentiert
'Public Declare Function FindClose '  Lib "kernel32" ( '  ByVal hFindFile As Long) As Long

Public Declare PtrSafe Function ShellExecuteEX Lib "shell32.dll" Alias "ShellExecuteEx" (lpShellExInfo As gtypTpShellExecuteInfo) As Long

Public Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Declare PtrSafe Function GetDesktopWindow Lib "user32" () As Long

Public Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Public Declare PtrSafe Function IsZoomed Lib "user32" (ByVal hwnd As Long) As Long

Public Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As Long) As Long

Public Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long

Public Declare PtrSafe Function MoveWindow Lib "user32" (ByVal hwnd As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long

Public Declare PtrSafe Function GetParent Lib "user32" (ByVal hwnd As Long) As Long

Public Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As Long, lpRect As gtypTpRect) As Long

Public Declare PtrSafe Sub GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As gtypTpRect)

Public Declare PtrSafe Function SetWindowText Lib "user32" Alias "SetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String) As Long

Public Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal lngIndex As Long) As Long

Public Declare PtrSafe Function FormatMessage Lib "kernel32" Alias "FormatMessageA" (ByVal dwFlags As Long, ByRef lpSource As Any, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As String, ByVal nSize As Long, ByRef Arguments As Long) As Long

Public Declare PtrSafe Function AddFontResource Lib "gdi32" Alias "AddFontResourceA" (ByVal lpFileName As String) As Long

Public Declare PtrSafe Function RemoveFontResource Lib "gdi32" Alias "RemoveFontResourceA" (ByVal lpFileName As String)

Public Declare PtrSafe Function GetKeyboardState Lib "user32" (kbArray As gtypTpKeyboardBytes) As Long

Public Declare PtrSafe Function SetKeyboardState Lib "user32" (kbArray As gtypTpKeyboardBytes) As Long

Public Declare PtrSafe Function LoadCursor Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long

Public Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Public Declare PtrSafe Function LoadCursorFromFile Lib "user32" Alias "LoadCursorFromFileA" (ByVal lpFileName As String) As Long

Public Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As gtypTpPointAPI) As Long

Public Declare PtrSafe Function CreatePopupMenu Lib "user32" () As Long

Public Declare PtrSafe Function DestroyMenu Lib "user32" (ByVal hmenu As Long) As Long

Public Declare PtrSafe Function AppendMenu Lib "user32" Alias "AppendMenuA" (ByVal hmenu As Long, ByVal wFlags As Long, ByVal wIDNewItem As Long, ByVal lpNewItem As String) As Long

Public Declare PtrSafe Function TrackPopUpMenu Lib "user32" Alias "TrackPopupMenu" (ByVal hmenu As Long, ByVal wFlags As Long, ByVal X As Long, ByVal Y As Long, ByVal nReserved As Long, ByVal hwnd As Long, lprc As gtypTpRect) As Long

Public Declare PtrSafe Function GetMessage Lib "user32" Alias "GetMessageA" (lpMsg As gtypTpMessage, ByVal hwnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long) As Long

Public Declare PtrSafe Function InternetGetConnectedState Lib "wininet.dll" (ByRef lpdwFlags As Long, ByVal dwReserved As Long) As Long

Public Declare PtrSafe Function InternetDial Lib "wininet.dll" (ByVal hwndParent As Long, ByVal lpszConnectoid As String, ByVal dwFlags As Long, ByRef lpdwConnection As Long, ByVal dwReserved As Long) As Long

Public Declare PtrSafe Function RasEnumEntriesA Lib "rasapi32.dll" (ByVal Reserved As String, ByVal lpszPhonebook As String, ByRef lptpRASEntryName As Any, ByRef lpcb As Long, ByRef lpcEntries As Long) As Long

Public Declare PtrSafe Function URLDownloadToFile Lib "urlmon" Alias "URLDownloadToFileA" (ByVal pCaller As Long, ByVal szURL As String, ByVal szFileName As String, ByVal dwReserved As Long, ByVal lpfnCB As Long) As Long

Public Declare PtrSafe Function SHGetPathFromIDList Lib "shell32.dll" (ByVal pidl As Long, ByVal pszPath As String) As Long

Public Declare PtrSafe Function SHGetSpecialFolderLocation Lib "shell32.dll" (ByVal hwndOwner As Long, ByVal nFolder As Long, pidl As gtypTpItemIDList) As Long

Public Declare PtrSafe Function SHBrowseForFolder Lib "shell32.dll" Alias "SHBrowseForFolderA" (lpBrowseInfo As gtypTpBrowseInfo) As Long

Public Declare PtrSafe Function CoTaskMemFree Lib "ole32.dll" (ByRef hMem As Long) As Long

Public Declare PtrSafe Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long

Public Declare PtrSafe Function SystemTimeToFileTime Lib "kernel32" (lpSystemTime As gtypTpSystemTime, lpFileTime As gtypTpFileTime) As Long

Public Declare PtrSafe Function LocalFileTimeToFileTime Lib "kernel32" (lpLocalFileTime As gtypTpFileTime, lpFileTime As gtypTpFileTime) As Long

Public Declare PtrSafe Function OpenFile Lib "kernel32" (ByVal lpFileName As String, lpReOpenBuff As gtypTpOpenFile, ByVal wStyle As Long) As Long

Public Declare PtrSafe Function SetFileTime Lib "kernel32" (ByVal hFile As Long, lpCreationTime As gtypTpFileTime, lpLastAccessTime As gtypTpFileTime, lpLastWriteTime As gtypTpFileTime) As Long

Public Declare PtrSafe Function GetFileVersionInfo Lib "version.dll" Alias "GetFileVersionInfoA" (ByVal lptstrFilename As String, ByVal dwHandle As Long, ByVal dwLen As Long, lpData As Any) As Long

Public Declare PtrSafe Function lStrCpy Lib "kernel32.dll" Alias "lstrcpyA" (ByVal lpString1 As Any, ByVal lpString2 As Any) As Long

Public Declare PtrSafe Function VerQueryValue Lib "version.dll" Alias "VerQueryValueA" (pBlock As Any, ByVal lpSubBlock As String, lplpBuffer As Long, puLen As Long) As Long

Public Declare PtrSafe Function GetFileVersionInfoSize Lib "version.dll" Alias "GetFileVersionInfoSizeA" (ByVal lptstrFilename As String, lpdwHandle As Long) As Long

Public Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer

Public Declare PtrSafe Function ChooseColor Lib "comdlg32.dll" Alias "ChooseColorA" (pChoosecolor As gtypTpColorStructure) As Long

Public Declare PtrSafe Function LoadImage Lib "user32" Alias "LoadImageA" (ByVal hInst As Long, ByVal lpsz As String, ByVal un1 As Long, ByVal n1 As Long, ByVal n2 As Long, ByVal un2 As Long) As Long

Public Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Public Declare PtrSafe Function WNetGetConnection32 Lib "MPR.DLL" Alias "WNetGetConnectionA" (ByVal lpszLocalName As String, ByVal lpszRemoteName As String, LSize As Long) As Long

Public Declare PtrSafe Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Public Declare PtrSafe Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Public Declare PtrSafe Function ShowCursor Lib "user32" (ByVal bShow As Long) As Long

Public Declare PtrSafe Sub SetLastError Lib "kernel32" (ByVal dwErrCode As Long)

Public Declare PtrSafe Function GetLastError Lib "kernel32" () As Long

Public Declare PtrSafe Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As gtypTpOSVersionInfo) As Long

Public Declare PtrSafe Sub InternetCloseHandle Lib "wininet.dll" (ByVal hInet As Long)

Public Declare PtrSafe Function InternetOpenA Lib "wininet.dll" (ByVal sAgent As String, ByVal lAccessType As Long, ByVal sProxyName As String, ByVal sProxyBypass As String, ByVal lFlags As Long) As Long

Public Declare PtrSafe Function InternetOpenUrlA Lib "wininet.dll" (ByVal hOpen As Long, ByVal sUrl As String, ByVal sHeaders As String, ByVal lLength As Long, ByVal lFlags As Long, ByVal lContext As Long) As Long

Public Declare PtrSafe Sub InternetReadFile Lib "wininet.dll" (ByVal hFile As Long, ByVal sBuffer As String, ByVal lNumBytesToRead As Long, lNumberOfBytesRead As Long)

Public Declare PtrSafe Function ChooseFont Lib "comdlg32.dll" Alias "ChooseFontA" (pChoosefont As gtypTpFontStruc) As Long

Public Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long

Public Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long

Public Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long

Public Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As Long) As Long

Public Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long

Public Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long

Public Declare PtrSafe Function GetTimeZoneInformation Lib "kernel32" (lpTimeZoneInformation As gtypTpTimeZoneInformation) As Long

Public Declare PtrSafe Function DllGetVersion Lib "comctl32.dll" (pdvi As gtypTpDLLVersionInfo) As Long

Public Declare PtrSafe Function SetCapture Lib "user32" (ByVal hwnd As Long) As Long

Public Declare PtrSafe Function PathCompactEx Lib "shlwapi.dll" Alias "PathCompactPathExA" (ByVal pszOut As String, ByVal pszSrc As String, ByVal cchMax As Integer, ByVal dwFlags As Long) As Integer

Public Declare PtrSafe Function GetTickCount Lib "kernel32.dll" () As Long

Public Declare PtrSafe Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long

Public Declare PtrSafe Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long

Public Declare PtrSafe Function RegSetValueExStr Lib "advapi32" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal szData As String, ByVal cbData As Long) As Long

Public Declare PtrSafe Function RegSetValueExLong Lib "advapi32" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, szData As Long, ByVal cbData As Long) As Long

Public Declare PtrSafe Function RegSetValueExByte Lib "advapi32" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, szData As Byte, ByVal cbData As Long) As Long

Public Declare PtrSafe Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long

Public Declare PtrSafe Function RegQueryValueExStr Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal szData As String, ByRef lpcbData As Long) As Long

Public Declare PtrSafe Function RegQueryValueExLong Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, szData As Long, ByRef lpcbData As Long) As Long

Public Declare PtrSafe Function RegQueryValueExByte Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, szData As Byte, ByRef lpcbData As Long) As Long

Public Declare PtrSafe Function RegCreateKeyEx Lib "advapi32" Alias "RegCreateKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal lngOptions As Long, ByVal samDesired As Long, lpSecurityAttributes As gtypTpSecurityAttributes, phkResult As Long, lpdwDisposition As Long) As Long

Public Declare PtrSafe Function RegEnumKeyEx Lib "advapi32.dll" Alias "RegEnumKeyExA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, lpcbName As Long, ByVal lpReserved As Long, ByVal lpClass As String, lpcbClass As Long, lpftLastWriteTime As gtypTpFileTime) As Long

Public Declare PtrSafe Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, ByVal cbName As Long) As Long

Public Declare PtrSafe Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, lpcbValueName As Long, ByVal lpReserved As Long, ByVal lpType As Long, ByVal lpData As Long, ByVal lpcbData As Long) As Long

Public Declare PtrSafe Function RegEnumValueLong Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, lpData As Long, lpcbData As Long) As Long

Public Declare PtrSafe Function RegEnumValueStr Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, ByVal lpData As String, lpcbData As Long) As Long

Public Declare PtrSafe Function RegEnumValueByte Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, lpData As Byte, lpcbData As Long) As Long

Public Declare PtrSafe Function RegQueryInfoKey Lib "advapi32.dll" Alias "RegQueryInfoKeyA" (ByVal hKey As Long, ByVal lpClass As String, lpcbClass As Long, ByVal lpReserved As Long, lpcSubKeys As Long, lpcbMaxSubKeyLen As Long, lpcbMaxClassLen As Long, lpcValues As Long, lpcbMaxValueNameLen As Long, lpcbMaxValueLen As Long, lpcbSecurityDescriptor As Long, lpftLastWriteTime As Any) As Long

Public Declare PtrSafe Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long

Public Declare PtrSafe Function RegDeleteValue Lib "advapi32.dll" Alias "RegDeleteValueA" (ByVal hKey As Long, ByVal lpValueName As String) As Long

Public Declare PtrSafe Sub CopyMemory2 Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, ByVal hpvSource As Long, ByVal cbCopy As Long)

Public Declare PtrSafe Function ExpandEnvironmentStrings Lib "kernel32" Alias "ExpandEnvironmentStringsA" (ByVal lpSrc As String, ByVal lpDst As String, ByVal nSize As Long) As Long

Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Declare PtrSafe Function NetWkstaGetInfo Lib "netapi32.dll" (ByVal sServerName$, ByVal lLevel&, vBuffer As Any) As Long

Public Declare PtrSafe Function NetGetDCName Lib "netapi32" (lpServer As Any, lpDomain As Any, vBuffer As Any) As Long

Public Declare PtrSafe Function NetServerEnum Lib "netapi32.dll" (vServername As Any, ByVal lLevel As Long, vBufptr As Any, lPrefmaxlen As Long, lEntriesRead As Long, lTotalEntries As Long, vServerType As Any, ByVal sDomain As String, vResumeHandle As Any) As Long

Public Declare PtrSafe Function WSAStartup Lib "WSOCK32.DLL" (ByVal wVersionRequired As Long, lpWSADATA As gtypTpWSAData) As Long

Public Declare PtrSafe Function WSACleanup Lib "WSOCK32.DLL" () As Long

Public Declare PtrSafe Function WSGetHostName Lib "WSOCK32.DLL" Alias "gethostname" (ByVal szHost As String, ByVal dwHostLen As Long) As Long

Public Declare PtrSafe Function WSGetHostByName Lib "WSOCK32.DLL" Alias "gethostbyname" (ByVal szHost As String) As Long

Public Declare PtrSafe Function WSGetHostByAdress Lib "WSOCK32.DLL" Alias "gethostbyaddr" (haddr As Long, ByVal hnlen As Long, ByVal addrType As Long) As Long

Public Declare PtrSafe Function IcmpCreateFile Lib "icmp.dll" () As Long

Public Declare PtrSafe Function IcmpCloseHandle Lib "icmp.dll" (ByVal IcmpHandle As Long) As Long

Public Declare PtrSafe Function IcmpSendEcho Lib "icmp.dll" (ByVal IcmpHandle As Long, ByVal DestinationAddress As Long, ByVal RequestData As String, ByVal RequestSize As Integer, RequestOptions As gtypTpICMPOptions, ReplyBuffer As gtypTpICMPEchoReply, ByVal ReplySize As Long, ByVal Timeout As Long) As Long

Public Declare PtrSafe Function ConvertIPToLong Lib "WSOCK32.DLL" Alias "inet_addr" (ByVal s As String) As Long

Public Declare PtrSafe Function NetApiBufferFree Lib "netapi32.dll" (ByVal lpBuffer As Long) As Long

Public Declare PtrSafe Sub StrCopyW Lib "kernel32" Alias "lstrcpyW" (vDest As Any, ByVal sSrc As Any)

Public Declare PtrSafe Function StrLenA Lib "kernel32" Alias "lstrlenA" (lpString As Any) As Long

Public Declare PtrSafe Function StrLenW Lib "kernel32" Alias "lstrlenW" (ByVal Ptr As Long) As Long



