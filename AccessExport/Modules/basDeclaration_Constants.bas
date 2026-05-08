Attribute VB_Name = "basDeclaration_Constants"
' Module     : basDeclaration_Constants
' Description:
' Procedures :
' Modified   :

'
' --------------------------------------------------
Option Explicit

'*** Constants *********************************************

Public Const gclngSQL_SUCCESS As Long = 0
Public Const gclngSQL_FETCH_NEXT As Long = 1
Public Const gclngSQL_FETCH_FIRST_USER As Long = 2
Public Const gclngSQL_FETCH_FIRST_SYSTEM As Long = 32

Public Const gcstrTLD As String = "com,net,edu,arpa,org,gov," & "museum,biz,info,pro,name,aero,coop,ac,ad,ae,af,ag," & "ai,al,am,an,ao,aq,ar,as,at,au,aw,az,ba,bb,bd,be,bf," & "bg,bh,bi,bj,bm,bn,bo,br,bs,bt,bv,bw,by,bz,ca,cc,cd," & "cf,cg,ch,ci,ck,cl,cm,cn,co,cr,cu,cv,cx,cy,cz,de,dj," & "dk,dm,do,dz,ec,ee,eg,eh,er,es,et,fi,fj,fk,fm,fo,fr," & "ga,gd,ge,gf,gg,gh,gi,gl,gm,gn,gp,gq,gr,gs,gt,gu,gw," & "gy,hk,hm,hn,hr,ht,hu,id,ie,il,im,in,io,iq,ir,is,it," & "je,jm,jo,jp,ke,kg,kh,ki,km,kn,kp,kr,kw,ky,kz,la,lb," & "lc,li,lk,lr,ls,lt,lu,lv,ly,ma,mc,md,mg,mh,mk,ml,mm," & "mn,mo,mp,mq,mr,ms,mt,mu,mv,mw,mx,my,mz,na,nc,ne,nf," & "ng,ni,nl,no,np,nr,nu,nz,om,pa,pe,pf,pg,ph,pk,pl,pm," & "pn,pr,ps,pt,pw,py,qa,re,ro,ru,rw,sa,sb,sc,sd,se,sg," & "sh,si,sj,sk,sl,sm,sn,so,sr,st,sv,sy,sz,tc,td,tf,tg," & "th,tj,tk,tm,tn,to,tp,tr,tt,tv,tw,tz,ua,ug,uk,um,us," & "uy,uz,va,vc,ve,vg,vi,vn,vu,wf,ws,ye,yt,yu,za,zm,zr,zw"

Public Const gcLOCALE_SABBREVCTRYNAME = &H7
Public Const gcLOCALE_SABBREVDAYNAME1 = &H31
Public Const gcLOCALE_SABBREVDAYNAME2 = &H32
Public Const gcLOCALE_SABBREVDAYNAME3 = &H33
Public Const gcLOCALE_SABBREVDAYNAME4 = &H34
Public Const gcLOCALE_SABBREVDAYNAME5 = &H35
Public Const gcLOCALE_SABBREVDAYNAME6 = &H36
Public Const gcLOCALE_SABBREVDAYNAME7 = &H37
Public Const gcLOCALE_SABBREVLANGNAME = &H3
Public Const gcLOCALE_SABBREVMONTHNAME1 = &H44
Public Const gcLOCALE_SABBREVMONTHNAME10 = &H4D
Public Const gcLOCALE_SABBREVMONTHNAME11 = &H4E
Public Const gcLOCALE_SABBREVMONTHNAME12 = &H4F
Public Const gcLOCALE_SABBREVMONTHNAME13 = &H100F
Public Const gcLOCALE_SABBREVMONTHNAME2 = &H45
Public Const gcLOCALE_SABBREVMONTHNAME3 = &H46
Public Const gcLOCALE_SABBREVMONTHNAME4 = &H47
Public Const gcLOCALE_SABBREVMONTHNAME5 = &H48
Public Const gcLOCALE_SABBREVMONTHNAME6 = &H49
Public Const gcLOCALE_SABBREVMONTHNAME7 = &H4A
Public Const gcLOCALE_SABBREVMONTHNAME8 = &H4B
Public Const gcLOCALE_SABBREVMONTHNAME9 = &H4C
Public Const gcLOCALE_SCOUNTRY = &H6
Public Const gcLOCALE_SCURRENCY = &H14
Public Const gcLOCALE_SDATE = &H1D
Public Const gcLOCALE_SDAYNAME1 = &H2A
Public Const gcLOCALE_SDAYNAME2 = &H2B
Public Const gcLOCALE_SDAYNAME3 = &H2C
Public Const gcLOCALE_SDAYNAME4 = &H2D
Public Const gcLOCALE_SDAYNAME5 = &H2E
Public Const gcLOCALE_SDAYNAME6 = &H2F
Public Const gcLOCALE_SDAYNAME7 = &H30
Public Const gcLOCALE_SDECIMAL = &HE
Public Const gcLOCALE_SENGCOUNTRY = &H1002
Public Const gcLOCALE_SENGLANGUAGE = &H1001
Public Const gcLOCALE_SGROUPING = &H10
Public Const gcLOCALE_SINTLSYMBOL = &H15
Public Const gcLOCALE_SLANGUAGE = &H2
Public Const gcLOCALE_SLIST = &HC
Public Const gcLOCALE_SLONGDATE = &H20
Public Const gcLOCALE_SMONDECIMALSEP = &H16
Public Const gcLOCALE_SMONGROUPING = &H18
Public Const gcLOCALE_SMONTHNAME1 = &H38
Public Const gcLOCALE_SMONTHNAME10 = &H41
Public Const gcLOCALE_SMONTHNAME11 = &H42
Public Const gcLOCALE_SMONTHNAME12 = &H43
Public Const gcLOCALE_SMONTHNAME2 = &H39
Public Const gcLOCALE_SMONTHNAME3 = &H3A
Public Const gcLOCALE_SMONTHNAME4 = &H3B
Public Const gcLOCALE_SMONTHNAME5 = &H3C
Public Const gcLOCALE_SMONTHNAME6 = &H3D
Public Const gcLOCALE_SMONTHNAME7 = &H3E
Public Const gcLOCALE_SMONTHNAME8 = &H3F
Public Const gcLOCALE_SMONTHNAME9 = &H40
Public Const gcLOCALE_SMONTHOUSANDSEP = &H17
Public Const gcLOCALE_SNATIVECTRYNAME = &H8
Public Const gcLOCALE_SNATIVEDIGITS = &H13
Public Const gcLOCALE_SNATIVELANGNAME = &H4
Public Const gcLOCALE_SNEGATIVESIGN = &H51
Public Const gcLOCALE_SPOSITIVESIGN = &H50
Public Const gcLOCALE_SSHORTDATE = &H1F
Public Const gcLOCALE_STHOUSAND = &HF
Public Const gcLOCALE_STIME = &H1E
Public Const gcLOCALE_STIMEFORMAT = &H1003

Public Const gcDRIVE_UNKNOWN = 0
Public Const gcDRIVE_NO_ROOT_DIR = 1
Public Const gcDRIVE_REMOVABLE = 2
Public Const gcDRIVE_FIXED = 3
Public Const gcDRIVE_REMOTE = 4
Public Const gcDRIVE_CDROM = 5
Public Const gcDRIVE_RAMDISK = 6

Public Const gcSEE_MASK_INVOKEIDLIST = &HC
Public Const gcSEE_MASK_NOCLOSEPROCESS = &H40
Public Const gcSEE_MASK_FLAG_NO_UI = &H400

Public Const gcSW_SHOWNORMAL = 1
Public Const gcSW_SHOWMINIMIZED = 2
Public Const gcSW_SHOWMAXIMIZED = 3
Public Const gcSW_SHOWMINNOACTIVE = 7
Public Const gcSW_SHOWNA = 8
Public Const gcSW_SHOWDEFAULT = 10

Public Const gcSWP_NOZORDER = &H4
Public Const gcSWP_NOMOVE = &H2
Public Const gcSWP_NOSIZE = &H1
Public Const gcSWP_NOACTIVATE = &H10

Public Const gcstrTRUE_VALUES As String = "y,1,t,yes,-1," & "true,on,ok,j,w,ja,wahr,ein,an,weiter"

Public Const gcstrFALSE_VALUES As String = "n,0,f,no,non," & "false,off,cancel,nein,falsch,aus,abbrechen"

Public Const gcSM_CXSCREEN = 0
Public Const gcSM_CYSCREEN = 1
Public Const gcSM_CLEANBOOT = 67
Public Const gcSM_CMONITORS = 80
Public Const gcSM_CMOUSEBUTTONS = 43
Public Const gcSM_MOUSEPRESENT = 19
Public Const gcSM_MOUSEWHEELPRESENT = 75
Public Const gcSM_SWAPBUTTON = 23
Public Const gcSM_SLOWMACHINE = 73

Public Const gcFORMAT_MESSAGE_FROM_SYSTEM = &H1000
Public Const gcFORMAT_MESSAGE_IGNORE_INSERTS = &H200
Public Const gcFORMAT_MESSAGE_MAX_WIDTH_MASK = &HFF

Public Const gcVK_CAPITAL = &H14
Public Const gcVK_NUMLOCK = &H90
Public Const gcVK_ESCAPE = &H1B
Public Const gcVK_LBUTTON = &H1

Public Const gcIDC_APPSTARTING = 32650&
Public Const gcIDC_ARROW = 32512&
Public Const gcIDC_CROSS = 32515&
Public Const gcIDC_IBEAM = 32513&
Public Const gcIDC_ICON = 32641&
Public Const gcIDC_NO = 32648&
Public Const gcIDC_SIZE = 32640&
Public Const gcIDC_SIZEALL = 32646&
Public Const gcIDC_SIZENESW = 32643&
Public Const gcIDC_SIZENS = 32645&
Public Const gcIDC_SIZENWSE = 32642&
Public Const gcIDC_SIZEWE = 32644&
Public Const gcIDC_UPARROW = 32516&
Public Const gcIDC_WAIT = 32514&
Public Const gcIDC_HAND = 32649&

Public Const gcWM_COMMAND = &H111
Public Const gcWM_LBUTTONUP = &H202
Public Const gcWM_GETICON = &H7F
Public Const gcWM_SETICON = &H80

Public Const gcICON_SMALL = 0
Public Const gcICON_BIG = 1

Public Const gcIMAGE_BITMAP = 0
Public Const gcIMAGE_ICON = 1
Public Const gcIMAGE_CURSOR = 2
Public Const gcIMAGE_ENHMETAFILE = 3

Public Const gcLR_DEFAULTCOLOR = &H0
Public Const gcLR_MONOCHROME = &H1
Public Const gcLR_COLOR = &H2
Public Const gcLR_COPYRETURNORG = &H4
Public Const gcLR_COPYDELETEORG = &H8
Public Const gcLR_LOADFROMFILE = &H10
Public Const gcLR_LOADTRANSPARENT = &H20
Public Const gcLR_DEFAULTSIZE = &H40
Public Const gcLR_LOADMAP3DCOLORS = &H1000
Public Const gcLR_CREATEDIBHeader = &H2000
Public Const gcLR_COPYFROMRESOURCE = &H4000
Public Const gcLR_SHARED = &H8000

Public Const gcMF_INSERT = &H0&
Public Const gcMF_CHANGE = &H80&
Public Const gcMF_APPEND = &H100&
Public Const gcMF_DELETE = &H200&
Public Const gcMF_REMOVE = &H1000&
Public Const gcMF_BYCOMMAND = &H0&
Public Const gcMF_BYPOSITION = &H400&
Public Const gcMF_SEPARATOR = &H800&
Public Const gcMF_ENABLED = &H0&
Public Const gcMF_GRAYED = &H1&
Public Const gcMF_DISABLED = &H2&
Public Const gcMF_UNCHECKED = &H0&
Public Const gcMF_CHECKED = &H8&
Public Const gcMF_USECHECKBITMAPS = &H200&
Public Const gcMF_STRING = &H0&
Public Const gcMF_BITMAP = &H4&
Public Const gcMF_OWNERDRAW = &H100&
Public Const gcMF_POPUP = &H10&
Public Const gcMF_MENUBARBREAK = &H20&
Public Const gcMF_MENUBREAK = &H40&
Public Const gcMF_UNHILITE = &H0&
Public Const gcMF_HILITE = &H80&
Public Const gcMF_SYSMENU = &H2000&
Public Const gcMF_HELP = &H4000&
Public Const gcMF_MOUSESELECT = &H8000&

Public Const gcTPM_LEFTBUTTON = &H0&
Public Const gcTPM_RIGHTBUTTON = &H2&
Public Const gcTPM_LEFTALIGN = &H0&
Public Const gcTPM_CENTERALIGN = &H4&
Public Const gcTPM_RIGHTALIGN = &H8&

Public Const gclngINTERNET_CONNECTION_MODEM As Long = &H1
Public Const gclngINTERNET_CONNECTION_LAN As Long = &H2
Public Const gclngINTERNET_CONNECTION_PROXY As Long = &H4
Public Const gclngINTERNET_CONNECTION_MODEM_BUSY As Long = &H8
Public Const gclngINTERNET_CONNECTION_OFFLINE As Long = &H20
Public Const gclngINTERNET_CONNECTION_CONFIGURED As Long = &H40

Public Const gclngINTERNET_RAS_INSTALLED As Long = &H10

Public Const gcINTERNET_AUTODIAL_FORCE_ONLINE = 1
Public Const gcINTERNET_AUTODIAL_FORCE_UNATTENDED = 2
Public Const gcINTERNET_AUTODIAL_FAILIFSECURITYCHECK = 4

Public Const gcintRAS_MAXENTRYNAME As Integer = 256

Public Const gCSIDL_CONTROLS = &H3
Public Const gCSIDL_COOKIES = &H21
Public Const gCSIDL_COMMON_ADMINTOOLS = &H2F
Public Const gCSIDL_COMMON_ALTSTARTUP = &H1E
Public Const gCSIDL_COMMON_APPDATA = &H23
Public Const gCSIDL_COMMON_DESKTOPDIRECTORY = &H19
Public Const gCSIDL_COMMON_DOCUMENTS = &H2E
Public Const gCSIDL_COMMON_FAVORITES = &H1F
Public Const gCSIDL_COMMON_MUSIC = &O35
Public Const gCSIDL_COMMON_PICTURES = &O36
Public Const gCSIDL_COMMON_PROGRAMS = &O17
Public Const gCSIDL_COMMON_STARTMENU = &H16
Public Const gCSIDL_COMMON_STARTUP = &H18
Public Const gCSIDL_COMMON_TEMPLATES = &H2D
Public Const gCSIDL_COMMON_VIDEO = &O37
Public Const gCSIDL_DESKTOP = &H0
Public Const gCSIDL_DESKTOPDIRECTORY = &H10
Public Const gCSIDL_FAVORITES = &H6
Public Const gCSIDL_FONTS = &H14
Public Const gCSIDL_HISTORY = &H22
Public Const gCSIDL_INTERNET_CACHE = &H20
Public Const gCSIDL_INTERNET = &H1
Public Const gCSIDL_DRIVES = &H11
Public Const gCSIDL_PERSONAL = &H5
Public Const gCSIDL_NETWORK = &H12
Public Const gCSIDL_NETHOOD = &H13
Public Const gCSIDL_PRINTERS = &H4
Public Const gCSIDL_PRINTHOOD = &H1B
Public Const gCSIDL_PROGRAMS = &H2
Public Const gCSIDL_RECENT = &H8
Public Const gCSIDL_BITBUCKET = &HA
Public Const gCSIDL_SENDTO = &H9
Public Const gCSIDL_STARTMENU = &HB
Public Const gCSIDL_STARTUP = &H7
Public Const gCSIDL_TEMPLATES = &H15

Public Const gcOF_READWRITE = &H2

Public Const gcMAX_SUBFOLDERS = 50

Public Const gCC_SOLIDCOLOR = &H80

Public Const gcNORMAL_PRIORITY_CLASS = &H20&

Public Const gcHWND_TOPMOST = -1
Public Const gcHWND_NOTOPMOST = -2

Public Const gclngBIF_BROWSEFORCOMPUTER As Long = &H1000
Public Const gclngBIF_BROWSEFORPRINTER  As Long = &H2000
Public Const gclngBIF_BROWSEINCLUDEFILES As Long = &H4000
Public Const gclngBIF_DONTGOBELOWDOMAIN  As Long = &H2
Public Const gclngBIF_EDITBOX  As Long = &H10
Public Const gclngBIF_RETURNFSANCESTORS  As Long = &H8
Public Const gclngBIF_RETURNONLYFSDIRS  As Long = &H1
Public Const gclngBIF_STATUSTEXT  As Long = &H4
'Public Const BIF_USENEWUI As Long = &H40  > CoInitialize/OLEInitialze
Public Const gclngBIF_VALIDATE  As Long = &H20

Public Const gcHWND_BROADCAST = &HFFFF&

Public Const gcWM_FONTCHANGE = &H1D

Public Const gcVER_PLATFORM_WIN32s = 0
Public Const gcVER_PLATFORM_WIN32_WINDOWS = 1
Public Const gcVER_PLATFORM_WIN32_NT = 2

Public Const gcMEM_MOVEABLE = &H2
Public Const gcMEM_ZEROINIT = &H40
Public Const gcHND = (gcMEM_MOVEABLE Or gcMEM_ZEROINIT)

Public Const gCF_SCREENFONTS = &H1
Public Const gCF_EFFECTS = &H100&
Public Const gCF_INITTOLOGFONTSTRUCT = &H40&

Public Const gcLOGPIXELSY = 90

Public Const gcFILE_ATTRIBUTE_READONLY = &H1
Public Const gcFILE_ATTRIBUTE_HIDDEN = &H2
Public Const gcFILE_ATTRIBUTE_SYSTEM = &H4
Public Const gcFILE_ATTRIBUTE_DIRECTORY = &H10
Public Const gcFILE_ATTRIBUTE_ARCHIVE = &H20
Public Const gcFILE_ATTRIBUTE_NORMAL = &H80
Public Const gcFILE_ATTRIBUTE_TEMPORARY = &H100
Public Const gcFILE_ATTRIBUTE_COMPRESSED = &H800

Public Const gcERROR_SUCCESS = &H0
Public Const gcERROR_ACCESS_DENIED = &H5
Public Const gcERROR_INVALID_DATA = &HD
Public Const gcERROR_MORE_DATA = &HEA
Public Const gcERROR_NO_MORE_ITEMS = &H103

Public Const gcHKEY_CLASSES_ROOT = &H80000000
Public Const gcHKEY_CURRENT_USER = &H80000001
Public Const gcHKEY_LOCAL_MACHINE = &H80000002
Public Const gcHKEY_USERS = &H80000003
Public Const gcHKEY_PERFORMANCE_DATA = &H80000004
Public Const gcHKEY_CURRENT_CONFIG = &H80000005
Public Const gcHKEY_DYN_DATA = &H80000006

Public Const gcREG_NONE = &H0
Public Const gcREG_SZ = &H1
Public Const gcREG_EXPAND_SZ = &H2
Public Const gcREG_BINARY = &H3
Public Const gcREG_DWORD = &H4
Public Const gcREG_DWORD_LITTLE_ENDIAN = &H4
Public Const gcREG_DWORD_BIG_ENDIAN = &H5
Public Const gcREG_LINK = &H6
Public Const gcREG_MULTI_SZ = &H7
Public Const gcREG_RESOURCE_LIST = &H8
Public Const gcREG_FULL_RESOURCE_DESCRIPTOR = &H9
Public Const gcREG_RESOURCE_REQUIREMENTS_LIST = &HA

Public Const gcREG_CREATED_NEW_KEY = &H1
Public Const gcREG_OPENED_EXISTING_KEY = &H2

Public Const gcREG_OPTION_NON_VOLATILE = &H0
Public Const gcREG_OPTION_VOLATILE = &H1

Public Const gcKEY_QUERY_VALUE = &H1
Public Const gcKEY_SET_VALUE = &H2
Public Const gcKEY_CREATE_SUB_KEY = &H4
Public Const gcKEY_ENUMERATE_SUB_KEYS = &H8
Public Const gcKEY_NOTIFY = &H10
Public Const gcKEY_CREATE_LINK = &H20
Public Const gcKEY_ALL_ACCESS = &H3F
Public Const gcKEY_WRITE = &H20006

Public Const gclngIP_SUCCESS As Long = 0
Public Const gclngIP_STATUS_BASE As Long = 11000
Public Const gclngIP_BUF_TOO_SMALL As Long = (11000 + 1)
Public Const gclngIP_DEST_NET_UNREACHABLE As Long = (11000 + 2)
Public Const gclngIP_DEST_HOST_UNREACHABLE As Long = (11000 + 3)
Public Const gclngIP_DEST_PROT_UNREACHABLE As Long = (11000 + 4)
Public Const gclngIP_DEST_PORT_UNREACHABLE As Long = (11000 + 5)
Public Const gclngIP_NO_RESOURCES As Long = (11000 + 6)
Public Const gclngIP_BAD_OPTION As Long = (11000 + 7)
Public Const gclngIP_HW_ERROR As Long = (11000 + 8)
Public Const gclngIP_PACKET_TOO_BIG As Long = (11000 + 9)
Public Const gclngIP_REQ_TIMED_OUT As Long = (11000 + 10)
Public Const gclngIP_BAD_REQ As Long = (11000 + 11)
Public Const gclngIP_BAD_ROUTE As Long = (11000 + 12)
Public Const gclngIP_TTL_EXPIRED_TRANSIT As Long = (11000 + 13)
Public Const gclngIP_TTL_EXPIRED_REASSEM As Long = (11000 + 14)
Public Const gclngIP_PARAM_PROBLEM As Long = (11000 + 15)
Public Const gclngIP_SOURCE_QUENCH As Long = (11000 + 16)
Public Const gclngIP_OPTION_TOO_BIG As Long = (11000 + 17)
Public Const gclngIP_BAD_DESTINATION As Long = (11000 + 18)
Public Const gclngIP_ADDR_DELETED As Long = (11000 + 19)
Public Const gclngIP_SPEC_MTU_CHANGE As Long = (11000 + 20)
Public Const gclngIP_MTU_CHANGE As Long = (11000 + 21)
Public Const gclngIP_UNLOAD As Long = (11000 + 22)
Public Const gclngIP_ADDR_ADDED As Long = (11000 + 23)
Public Const gclngIP_GENERAL_FAILURE As Long = (11000 + 50)
Public Const gclngMAX_IP_STATUS As Long = (11000 + 50)
Public Const gclngIP_PENDING As Long = (11000 + 255)
Public Const gclngPING_TIMEOUT As Long = 500

Public Const gcSV_TYPE_WORKSTATION = &H1
Public Const gcSV_TYPE_SERVER = &H2
Public Const gcSV_TYPE_SQLSERVER = &H4
Public Const gcSV_TYPE_DOMAIN_ctl = &H8
Public Const gcSV_TYPE_DOMAIN_BAKctl = &H10
Public Const gcSV_TYPE_TIMESOURCE = &H20
Public Const gcSV_TYPE_AFP = &H40
Public Const gcSV_TYPE_NOVELL = &H80
Public Const gcSV_TYPE_DOMAIN_MEMBER = &H100
Public Const gcSV_TYPE_LOCAL_LIST_ONLY = &H40000000
Public Const gcSV_TYPE_PRINT = &H200
Public Const gcSV_TYPE_DIALIN = &H400
Public Const gcSV_TYPE_XENIX_SERVER = &H800
Public Const gcSV_TYPE_MFPN = &H4000
Public Const gcSV_TYPE_NT = &H1000
Public Const gcSV_TYPE_WFW = &H2000
Public Const gcSV_TYPE_SERVER_NT = &H8000
Public Const gcSV_TYPE_POTENTIAL_BROWSER = &H10000
Public Const gcSV_TYPE_BACKUP_BROWSER = &H20000
Public Const gcSV_TYPE_MASTER_BROWSER = &H40000
Public Const gcSV_TYPE_DOMAIN_MASTER = &H80000
Public Const gcSV_TYPE_DOMAIN_ENUM = &H80000000
Public Const gcSV_TYPE_WINDOWS = &H400000
Public Const gcSV_TYPE_ALL = &HFFFFFFFF

Public Const gclngWS_VER_REQ As Long = &H101
Public Const gclngWS_VER_MAJOR As Long = gclngWS_VER_REQ \ &H100 And &HFF&
Public Const gclngWS_VER_MINOR As Long = gclngWS_VER_REQ And &HFF&



