Attribute VB_Name = "basOGL2007"
' Module     : basOGL2007
' Description:
' Procedures : InitGDIP()
'              ShutDownGDIP()
'              LoadPicturePlus(sFilename As String) As StdPicture
'              ResampleImage(ByVal Image As stdole.Picture, ByVal Width As Long, ByVal Height As Long, Optional bSharpen As Boolean = True) As StdPicture
'              MakeThumb(ByVal Image As stdole.Picture, Width As Long, Height As Long, Optional BackColor As Long = 8421504) As StdPicture
'              MergeImages(ByVal Image1 As stdole.Picture, ByVal Image2 As stdole.Picture, Optional delta As Single = 0.5, Optional bMaxScreen As Boolean = True) As StdPicture
'              ImageMakeAlpha(Image As StdPicture, Optional AlphaColor As Long = -1, Optional SavePNGFile As Variant) As StdPicture
'              OverlayImages(ByVal ImageMain As stdole.Picture, ByVal ImageOverlay As stdole.Picture, ByVal alpha As Single, X As Long, Y As Long, Optional AlphaColor As Long = -1) As StdPicture
'              GetImageSize(ByVal Image As stdole.Picture) As gtypTSize
'              SaveImage(ByRef Image As StdPicture, sFile As String, PicType As gePicFileType, Optional Quality As Byte = 80) As Boolean
'              ImageDrawFrame(Image As StdPicture, Optional color1 As Long, Optional color2 As Long, Optional FrameWidth As Long = 1) As StdPicture
'              BlurImage(Image As StdPicture, BlurRadius As Long) As StdPicture
'              BrightnessContrast(Image As StdPicture, Optional Brightness As Long, Optional Contrast As Long) As StdPicture
'              Saturation(Image As StdPicture, lSaturation As Long) As StdPicture
'              ArrayFromPicture(ByVal Image As stdole.Picture, PicType As gePicFileType, Optional Quality As Byte = 80) As Byte()
'              ArrayToPicture(ByRef PicBin() As Byte) As stdole.Picture
'              CreateEffect(lEffect As geEffects) As Long
'              SetSharpenParameters(iEffect As Long, ByVal Radius As Single, ByVal Amount As Single) As Long
'              SetBlurParameters(iEffect As Long, ByVal Radius As Single) As Long
'              SetBrightnessContrastParameters(iEffect As Long, ByVal brightnessLevel As Long, ByVal contrastLevel As Long) As Long
'              SetSaturationParameters(iEffect As Long, lSaturation As Long)
'              GetIconPic(sFilename As String) As StdPicture
'              GetScreenRes() As gtypTSize
'              BitmapToPicture(ByVal hBmp As Long, Optional bIsIcon As Boolean = False) As stdole.Picture
'              ColorSetAlpha(ByVal lColor As Long, ByVal alpha As Byte) As Long
'              GetRGBFromGDIP(ByVal lColor As Long) As Long
'              RGB2ARGB(ByVal lColor As Long) As Long
'              UnRGB(lRGB As Long) As mtypT_RGB
'              RGBToHLS(lRGB As Long) As gtypT_HLS
'              HLSToRGB(H As Integer, l As Integer, s As Integer) As Long
'              LightenColor(lRGB As Long, Factor As Double) As Long
'              GetSpecFolder(id As Long) As String
'              GetFileExt(sFile As String) As String
'              VerboseGDIPLusError(ErrNo As Long) As String
'              MaskFromPicture(ByVal Image As StdPicture, Optional TransColor As Variant) As StdPicture
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'*********************************
'* Office Graphics Library Modul *
'* © mossSOFT 11/2006            *
'* Sascha Trowitzsch             *
'*********************************

Public Const gcUID_IPicture = "{7BF80980-BF32-101A-8BBB-00AA00300CAB}"    'IPicture

Public Enum geEffects
    BlurEffect = 1
    SharpenEffect = 2
    ColorMatrixEffect = 3
    ColorLUTEffect = 4
    BrightnessContrastEffect = 5
    HueSaturationEffect = 6
    LevelEffect = 7
    TintEffect = 8
    ColorBalanceEffect = 9
    RedEyeCorrectionEffect = 10
    ColorCurveEffect = 11
End Enum

Public Enum gePicFileType
    pictypeBMP = 1
    pictypeGIF = 2
    pictypePNG = 3
    pictypeJPG = 4
    pictypeTIF = 5
    pictypeICO = 6
    pictypeUnk = 7
End Enum

Private Type mtypT_RGB
    Red As Byte
    Green As Byte
    Blue As Byte
End Type

Public Type gtypT_HLS
    hue As Integer
    Luminance As Integer
    Saturation As Integer
End Type

Public Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Public Type gtypTSize
    X As Double
    Y As Double
End Type

Public Type gtypRect
    Bottom As Long
    Left As Long
    Right As Long
    Top As Long
End Type

Public Type gtypRECTL
    Bottom As Long
    Left As Long
    Right As Long
    Top As Long
End Type

Private Type mtypPICTDESC
    cbSizeOfStruct As Long
    PicType As Long
    hImage As Long
    xExt As Long
    yExt As Long
End Type

Public Enum gePStatus
    OK = 0
    GenericError = 1
    InvalidParameter = 2
    OutOfMemory = 3
    ObjectBusy = 4
    InsufficientBuffer = 5
    NotImplemented = 6
    Win32Error = 7
    WrongState = 8
    Aborted = 9
    FileNotFound = 10
    ValueOverflow = 11
    AccessDenied = 12
    UnknownImageFormat = 13
    FontFamilyNotFound = 14
    FontStyleNotFound = 15
    NotTrueTypeFont = 16
    UnsupportedGdiplusVersion = 17
    GdiplusNotInitialized = 18
    PropertyNotFound = 19
    PropertyNotSupported = 20
End Enum

Private Type mtypGDIPStartupInput
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Type mtypEncoderParameter
    UUID As GUID
    NumberOfValues As Long
    type As Long
    value As Long
End Type

Private Type mtypEncoderParameters
    count As Long
    Parameter As mtypEncoderParameter
End Type

Public Enum gePixelFormat
    PixelFormat1bppIndexed = &H30101
    PixelFormat4bppIndexed = &H30402
    pixelFormat8bppIndexed = &H30803
    PixelFormat16bppGreyScale = &H101004
    PixelFormat16bppRGB555 = &H21005
    PixelFormat16bppRGB565 = &H21006
    PixelFormat16bppARGB1555 = &H61007
    PixelFormat24bppRGB = &H21808
    PixelFormat32bppRGB = &H22009
    PixelFormat32bppARGB = &H26200A
    PixelFormat32bppPARGB = &HE200B
    PixelFormat32bppCMYK = &H200F   '&H2200F ??
    PixelFormat48bppRGB = &H10300C
    PixelFormat64bppARGB = &H34400D
    PixelFormat64bppPARGB = &H1C400E
    PixelFormatMax = &H10
End Enum

Public Enum geColorAdjustType
    ColorAdjustTypeDefault = 0
    ColorAdjustTypeBitmap = 1
    ColorAdjustTypeBrush = 2
    ColorAdjustTypePen = 3
    ColorAdjustTypeText = 4
    ColorAdjustTypeCount = 5
    ColorAdjustTypeAny = 6
End Enum

Public Enum geColorMatrixFlags
    ColorMatrixFlagsDefault = 0
    ColorMatrixFlagsSkipGrays = 1
    ColorMatrixFlagsAltGray = 2
End Enum

Public Type gtypColorMatrix
    m(0 To 4, 0 To 4) As Single
End Type

Public Enum gePaletteFlags
    PaletteFlagsHasAlpha = &H1
    PaletteFlagsGrayScale = &H2
    PaletteFlagsHalftone = &H4
End Enum

Public Type gtypColorPalette
    flags As gePaletteFlags
    count As Long
    Entries(0 To 255) As Long
End Type

Private Enum meDitherType
    DitherTypeNone = 0
    DitherTypeSolid = 1
    DitherTypeOrdered4x4 = 2
    DitherTypeOrdered8x8 = 3
    DitherTypeOrdered16x16 = 4
    DitherTypeSpiral4x4 = 5
    DitherTypeSpiral8x8 = 6
    DitherTypeDualSpiral4x4 = 7
    DitherTypeDualSpiral8x8 = 8
    DitherTypeErrorDiffusion = 9
    DitherTypeMax = 10
End Enum

Public Enum gePaletteType
    PaletteTypeCustom = 0
    PaletteTypeOptimal = 1
    PaletteTypeFixedBW = 2
    PaletteTypeFixedHalftone8 = 3
    PaletteTypeFixedHalftone27 = 4
    PaletteTypeFixedHalftone64 = 5
    PaletteTypeFixedHalftone125 = 6
    PaletteTypeFixedHalftone216 = 7
    PaletteTypeFixedHalftone252 = 8
    PaletteTypeFixedHalftone256 = 9
End Enum

Public Enum gePUnit
    UnitWorld = 0       ' World coordinate (non-physical unit)
    UnitDisplay = 1     ' Variable -- for PageTransform only
    UnitPixel = 2       ' Each unit is one device pixel.
    UnitPoint = 3       ' Each unit is a printer's point, or 1/72 inch.
    UnitInch = 4        ' Each unit is 1 inch.
    UnitDocument = 5    ' Each unit is 1/300 inch.
    UnitMillimeter = 6  ' Each unit is 1 millimeter.
End Enum

Public Type gtypRGBQUAD
    rgbBlue As Byte
    rgbGreen As Byte
    rgbRed As Byte
    rgbReserved As Byte
End Type

Public Type gtypCOLORBYTES
    BlueByte As Byte
    GreenByte As Byte
    RedByte As Byte
    AlphaByte As Byte
End Type

Public Type gtypCOLORLONG
    longval As Long
End Type

Public Type gtypBitmapData
    Width As Long
    Height As Long
    stride As Long
    PixelFormat As Long
    scan0 As Long
    Reserved As Long
End Type

Public Enum geImageLockMode
    ImageLockModeRead = &H1
    ImageLockModeWrite = &H2
    ImageLockModeUserInputBuf = &H4
End Enum

Private Type mtypSharpenParameters
    Radius As Single
    Amount As Single
End Type

Private Type mtypBlurParameters
    Radius As Single
    ExpandEdges As Long
End Type

Private Type mtypBrightnessContrastParameters
    brightnessLevel As Long
    contrastLevel As Long
End Type

Private Type mtypTintParams
    hue As Long
    Amount As Long
End Type

Private Type mtypHueSaturationLightnessParameters
    hueLevel As Long
    saturationLevel As Long
    lightnessLevel As Long
End Type

Private Type mtypLevelsParameters
    highlight As Long
    midtone As Long
    shadow As Long
End Type

Private Type mtypColorBalanceParameters
    cyanRed As Long
    magentaGreen As Long
    yellowBlue As Long
End Type

Private Type mtypColorLUTParameters
    lutB(1 To 256) As Byte
    lutG(1 To 256) As Byte
    lutR(1 To 256) As Byte
    lutA(1 To 256) As Byte
End Type

Private Enum meCurveAdjustments
    AdjustExposure
    AdjustDensity
    AdjustContrast
    AdjustHighlight
    AdjustShadow
    AdjustMidtone
    AdjustWhiteSaturation
    AdjustBlackSaturation
End Enum

Private Enum meCurveChannel
    CurveChannelAll
    CurveChannelRed
    CurveChannelGreen
    CurveChannelBlue
End Enum

Private Type mtypColorCurveParameters
    adjustment As meCurveAdjustments
    Channel As meCurveChannel
    adjustValue As Long
End Type

Private Type mtypRedEyeCorrectionParameters
    numberOfAreas As Long
    areas() As gtypRect
End Type

Private Declare PtrSafe Function LoadLibrary Lib "kernel32.dll" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare PtrSafe Function FreeLibrary Lib "kernel32.dll" (ByVal hLibModule As Long) As Long
Private Declare PtrSafe Function GetProcAddress Lib "kernel32.dll" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32.dll" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare PtrSafe Function GetModuleFileName Lib "kernel32.dll" Alias "GetModuleFileNameA" (ByVal hModule As Long, ByVal lpFileName As String, ByVal nSize As Long) As Long

Private Declare PtrSafe Function OleCreatePictureIndirect Lib "olepro32.dll" (lpPictDesc As mtypPICTDESC, riid As GUID, ByVal fPictureOwnsHandle As Long, IPic As IPicture) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As Any, pCLSID As GUID) As Long

Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As Long) As Long
Private Declare PtrSafe Function GlobalSize Lib "kernel32.dll" (ByVal hMem As Long) As Long
Private Declare PtrSafe Function GlobalLock Lib "kernel32.dll" (ByVal hMem As Long) As Long
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32.dll" (ByVal hMem As Long) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare PtrSafe Sub MoveMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByRef Source As Byte, ByVal Length As Long)

Private Declare PtrSafe Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As Long, ByVal fDeleteOnRelease As Long, ByRef ppstm As Any) As Long
Private Declare PtrSafe Function GetHGlobalFromStream Lib "ole32.dll" (ByVal pstm As Any, ByRef phglobal As Long) As Long

Private Declare PtrSafe Function GetDesktopWindow Lib "user32.dll" () As Long
Private Declare PtrSafe Function GetClientRect Lib "user32.dll" (ByVal hwnd As Long, ByRef lpRect As gtypRect) As Long
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare PtrSafe Function CreateBitmap Lib "gdi32" (ByVal nWidth As Long, ByVal nHeight As Long, ByVal nPlanes As Long, ByVal nBitCount As Long, lpBits As Any) As Long
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare PtrSafe Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function PatBlt Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal dwRop As Long) As Long
Private Declare PtrSafe Sub ColorRGBToHLS Lib "shlwapi.dll" (ByVal clrRGB As Long, ByRef pwHue As Integer, ByRef pwLuminance As Integer, ByRef pwSaturation As Integer)
Private Declare PtrSafe Function ColorHLSToRGB Lib "shlwapi.dll" (ByVal wHue As Integer, ByVal wLuminance As Integer, ByVal wSaturation As Integer) As Long

Private Declare PtrSafe Function ExtractAssociatedIcon Lib "shell32.dll" Alias "ExtractAssociatedIconA" (ByVal hInst As Long, ByVal lpIconPath As String, lpiIcon As Long) As Long
Public Declare PtrSafe Function LockWindowUpdate Lib "user32.dll" (ByVal hwndLock As Long) As Long

Private Declare PtrSafe Function GdiplusStartup Lib "ogl" (token As Long, inputbuf As mtypGDIPStartupInput, Optional ByVal outputbuf As Long = 0) As Long
Private Declare PtrSafe Function GdiplusShutdown Lib "ogl" (ByVal token As Long) As Long
Private Declare PtrSafe Function GdipCreateBitmapFromFile Lib "ogl" (ByVal FileName As Long, BITMAP As Long) As Long
Private Declare PtrSafe Function GdipCreateBitmapFromScan0 Lib "ogl" (ByVal Width As Long, ByVal Height As Long, ByVal stride As Long, ByVal PixelFormat As Long, scan0 As Any, BITMAP As Long) As Long

Private Declare PtrSafe Function GdipCreateFromHDC Lib "ogl" (ByVal hdc As Long, GpGraphics As Long) As Long
Private Declare PtrSafe Function GdipGetImageGraphicsContext Lib "ogl" (ByVal Image As Long, graphics As Long) As Long
Private Declare PtrSafe Function GdipDeleteGraphics Lib "ogl" (ByVal graphics As Long) As Long
Private Declare PtrSafe Function GdipDrawImageRect Lib "ogl" (ByVal graphics As Long, ByVal Image As Long, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single) As Long
Private Declare PtrSafe Function GdipGraphicsClear Lib "ogl" (ByVal graphics As Long, ByVal lColor As Long) As Long
Private Declare PtrSafe Function GdipSetCompositingQuality Lib "ogl" (ByVal graphics As Long, ByVal CompositingQlty As Long) As Long

Private Declare PtrSafe Function GdipCreateImageAttributes Lib "ogl" (imageattr As Long) As Long
Private Declare PtrSafe Function GdipDrawImageRectRectI Lib "ogl" (ByVal graphics As Long, ByVal Image As Long, ByVal dstx As Long, ByVal dsty As Long, ByVal dstwidth As Long, ByVal dstheight As Long, ByVal srcx As Long, ByVal srcy As Long, ByVal srcwidth As Long, ByVal srcheight As Long, ByVal srcUnit As gePUnit, Optional ByVal imageAttributes As Long = 0, Optional ByVal callback As Long = 0, Optional ByVal callbackData As Long = 0) As Long
Private Declare PtrSafe Function GdipDisposeImageAttributes Lib "ogl" (ByVal imageattr As Long) As Long
Private Declare PtrSafe Function GdipSetImageAttributesColorKeys Lib "ogl" (ByVal imageattr As Long, ByVal ClrAdjType As geColorAdjustType, ByVal enableFlag As Long, ByVal colorLow As Long, ByVal colorHigh As Long) As Long
Private Declare PtrSafe Function GdipCloneImageAttributes Lib "ogl" (ByVal imageattr As Long, cloneImageattr As Long) As Long
Private Declare PtrSafe Function GdipResetImageAttributes Lib "ogl" (ByVal imageattr As Long, ByVal ClrAdjType As geColorAdjustType) As Long
Private Declare PtrSafe Function GdipSetImageAttributesColorMatrix Lib "ogl" (ByVal imageattr As Long, ByVal ClrAdjType As geColorAdjustType, ByVal enableFlag As Long, colourMatrix As gtypColorMatrix, grayMatrix As Any, ByVal flags As geColorMatrixFlags) As Long
Private Declare PtrSafe Function GdipSetImageAttributesGamma Lib "ogl" (ByVal imageattr As Long, ByVal ClrAdjType As geColorAdjustType, ByVal enableFlag As Long, ByVal gamma As Single) As Long
Private Declare PtrSafe Function GdipGetImageAttributesAdjustedPalette Lib "ogl" (ByVal imageattr As Long, colorPal As gtypColorPalette, ByVal ClrAdjType As geColorAdjustType) As Long

Private Declare PtrSafe Function GdipGetImagePixelFormat Lib "ogl" (ByVal Image As Long, PixelFormat As Long) As Long

Private Declare PtrSafe Function GdipGetImagePalette Lib "ogl" (ByVal Image As Long, palette As gtypColorPalette, ByVal size As Long) As Long
Private Declare PtrSafe Function GdipSetImagePalette Lib "ogl" (ByVal Image As Long, palette As gtypColorPalette) As Long
Private Declare PtrSafe Function GdipGetImagePaletteSize Lib "ogl" (ByVal Image As Long, size As Long) As Long

Private Declare PtrSafe Function GdipBitmapGetPixel Lib "ogl" (ByVal BITMAP As Long, ByVal X As Long, ByVal Y As Long, color As Long) As Long
Private Declare PtrSafe Function GdipBitmapLockBits Lib "ogl" (ByVal BITMAP As Long, rect As gtypRECTL, ByVal flags As geImageLockMode, ByVal PixelFormat As Long, lockedBitmapData As gtypBitmapData) As Long
Private Declare PtrSafe Function GdipBitmapUnlockBits Lib "ogl" (ByVal BITMAP As Long, lockedBitmapData As gtypBitmapData) As Long

Private Declare PtrSafe Function GdipDisposeImage Lib "ogl" (ByVal Image As Long) As Long
Private Declare PtrSafe Function GdipCreateHBITMAPFromBitmap Lib "ogl" (ByVal BITMAP As Long, hbmReturn As Long, ByVal background As Long) As Long
Private Declare PtrSafe Function GdipCreateHICONFromBitmap Lib "ogl" (ByVal BITMAP As Long, hbmReturn As Long) As Long
Private Declare PtrSafe Function GdipGetImageThumbnail Lib "ogl" (ByVal Image As Long, ByVal thumbWidth As Long, ByVal thumbHeight As Long, thumbImage As Long, Optional ByVal callback As Long = 0, Optional ByVal callbackData As Long = 0) As Long
Private Declare PtrSafe Function GdipCreateBitmapFromHBITMAP Lib "ogl" (ByVal hbm As Long, ByVal hpal As Long, BITMAP As Long) As Long
Private Declare PtrSafe Function GdipCreateBitmapFromHICON Lib "ogl" (ByVal hicon As Long, BITMAP As Long) As Long
Private Declare PtrSafe Function GdipGetImageWidth Lib "ogl" (ByVal Image As Long, Width As Long) As Long
Private Declare PtrSafe Function GdipGetImageHeight Lib "ogl" (ByVal Image As Long, Height As Long) As Long
Private Declare PtrSafe Function GdipSaveImageToFile Lib "ogl" (ByVal Image As Long, ByVal FileName As Long, clsidEncoder As GUID, encoderParams As Any) As Long
Private Declare PtrSafe Function GdipSaveImageToStream Lib "ogl" (ByVal Image As Long, ByVal stream As IUnknown, clsidEncoder As GUID, encoderParams As Any) As Long
Private Declare PtrSafe Function GdipLoadImageFromStream Lib "ogl" (ByVal stream As IUnknown, Image As Long) As Long
Private Declare PtrSafe Function GdipCreateEffect Lib "ogl" (ByVal cid1 As Long, ByVal cid2 As Long, ByVal cid3 As Long, ByVal cid4 As Long, Effect As Long) As Long
Private Declare PtrSafe Function GdipSetEffectParameters Lib "ogl" (ByVal Effect As Long, params As Any, ByVal size As Long) As Long
Private Declare PtrSafe Function GdipBitmapApplyEffect Lib "ogl" (ByVal Image As Long, ByVal Effect As Long, ByVal roi As Long, ByVal useAuxData As Long, ByVal auxData As Long, ByVal auxDataSize As Long) As Long
Private Declare PtrSafe Function GdipDeleteEffect Lib "ogl" (ByVal Effect As Long) As Long
Private Declare PtrSafe Function GdipInitializePalette Lib "ogl" (ByVal palette As Long, ByVal APaletteType As gePaletteType, ByVal optimalColors As Long, ByVal useTransparentColor As Long, ByVal BITMAP As Long) As Long
Private Declare PtrSafe Function GdipBitmapConvertFormat Lib "ogl" (ByVal Image As Long, ByVal Format As gePixelFormat, ByVal ADitherType As meDitherType, ByVal APaletteType As gePaletteType, ByRef palette As gtypColorPalette, ByVal alphaThresholdPercent As Single) As Long

Private mlngLGDIP As Long
Private mlngHMod As Long

Sub InitGDIP()

    On Error GoTo PROC_ERR

    Dim TGDP As mtypGDIPStartupInput
    Dim strSSharedFolder As String

    If mlngHMod = 0 Then
        strSSharedFolder = GetSpecFolder(43) & "\Microsoft Shared\Office12"
        mlngHMod = LoadLibrary(strSSharedFolder & "\ogl.dll")
    End If
    If mlngHMod = 0 Then
        MsgBox "Office Graphics Library konnte nicht geladen werden", vbCritical, "mdlOGL2007"
        Exit Sub
    End If

    If mlngLGDIP <> 0 Then
        ShutDownGDIP
    End If

    TGDP.GdiplusVersion = 1
    GdiplusStartup mlngLGDIP, TGDP

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.InitGDIP"
    Resume PROC_EXIT

End Sub

Sub ShutDownGDIP()

    On Error GoTo PROC_ERR

    If mlngLGDIP <> 0 Then
        GdiplusShutdown mlngLGDIP
        mlngLGDIP = 0
    End If
    If mlngHMod <> 0 Then
        FreeLibrary mlngHMod
        mlngHMod = 0
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.ShutDownGDIP"
    Resume PROC_EXIT

End Sub

Function LoadPicturePlus(sFilename As String) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngHBmp As Long
    Dim lngHPic As Long
    Dim lngRet As Long

    If Dir(sFilename) = "" Then
        Err.Raise 53, "mdlGDIPlus2", "Datei " & sFilename & " existiert nicht"
        Exit Function
    End If

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If
    'lngRet = GdipCreateBitmapFromFile(StrPtr(sFilename), lngHPic)
    'If lngRet = 0 Then
    '    lngRet = GdipCreateHBITMAPFromBitmap(lngHPic, lngHBmp, 0&)
    '    If lngHBmp <> 0 Then
    '        Set LoadPicturePlus = BitmapToPicture(lngHBmp)
    '        GdipDisposeImage lngHPic
    '    Else
    '        Err.Raise vbObjectError + 303, "mdlGDIPlus2", VerboseGDIPLusError(lngRet)
    '    End If
    'Else
    '    Err.Raise vbObjectError + 301, "mdlGDIPlus2", VerboseGDIPLusError(lngRet)
    'End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.LoadPicturePlus"
    Resume PROC_EXIT

End Function

Function ResampleImage(ByVal Image As stdole.Picture, ByVal Width As Long, ByVal Height As Long, Optional bSharpen As Boolean = True) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngRet As Long
    Dim lngLbitmap As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    If Image.type = 1 Then
        lngRet = GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap)
    Else
        lngRet = GdipCreateBitmapFromHICON(Image.Handle, lngLbitmap)
    End If
    If lngRet = 0 Then
        Dim lngLThumb As Long
        Dim lngHBitmap As Long

        lngRet = GdipGetImageThumbnail(lngLbitmap, Width, Height, lngLThumb, 0, 0)
        If lngRet = 0 Then
            If bSharpen Then
                Dim lngIEffect As Long
                lngIEffect = CreateEffect(SharpenEffect)
                If lngIEffect <> 0 Then
                    lngRet = SetSharpenParameters(lngIEffect, 1, 100)
                    If lngRet = 0 Then
                        GdipBitmapApplyEffect lngLThumb, lngIEffect, 0, 0, 0, 0
                    End If
                    lngRet = GdipDeleteEffect(lngIEffect)
                End If
            End If
            If Image.type = 3 Then  'Image-Type 3 heißt : Icon!
                lngRet = GdipCreateHICONFromBitmap(lngLThumb, lngHBitmap)
                Set ResampleImage = BitmapToPicture(lngHBitmap, True)
            Else
                lngRet = GdipCreateHBITMAPFromBitmap(lngLThumb, lngHBitmap, 0)
                Set ResampleImage = BitmapToPicture(lngHBitmap)
            End If

            GdipDisposeImage lngLThumb
        Else
            Err.Raise vbObjectError + 305, "mdlGDIPlus2", VerboseGDIPLusError(lngRet)
        End If
        GdipDisposeImage lngLbitmap
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.ResampleImage"
    Resume PROC_EXIT

End Function

'Vorschaubild aus Image erstellen
'Dabei wird ein Hintergrund um das Image herum erstellt.
'Width, Height: Breite und Höhe des zu erzeugenden Vorschaubildes
'BackColor: Optional; Hintergrundfarbe (Rahmen); Voreinstellung ist neutrales Grau
Function MakeThumb(ByVal Image As stdole.Picture, Width As Long, Height As Long, Optional BackColor As Long = 8421504) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngRet As Long
    Dim lngLbitmap As Long
    Dim lngLGraph As Long
    Dim lngHdc As Long
    Dim lngHBmp As Long
    Dim lngHBrush As Long
    Dim X As Long
    Dim Y As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If
    lngRet = GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap)
    If lngRet = 0 Then
        GdipGetImageWidth lngLbitmap, X
        GdipGetImageHeight lngLbitmap, Y

        lngHdc = CreateCompatibleDC(0)
        lngHBmp = CreateBitmap(Width, Width, GetDeviceCaps(lngHdc, 14), GetDeviceCaps(lngHdc, 12), ByVal 0&)
        lngHBmp = SelectObject(lngHdc, lngHBmp)
        lngHBrush = CreateSolidBrush(BackColor)
        lngHBrush = SelectObject(lngHdc, lngHBrush)
        PatBlt lngHdc, 0, 0, Width, Height, &HF00021   'Modus PATCOPY
        DeleteObject SelectObject(lngHdc, lngHBrush)
        lngRet = GdipCreateFromHDC(lngHdc, lngLGraph)
        lngRet = GdipDrawImageRect(lngLGraph, lngLbitmap, (Width - X) / 2, (Height - Y) / 2, X, Y)
        lngHBmp = SelectObject(lngHdc, lngHBmp)
        Set MakeThumb = BitmapToPicture(lngHBmp)

        DeleteDC lngHdc
        GdipDisposeImage lngLbitmap
        GdipDeleteGraphics lngLGraph
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.MakeThumb"
    Resume PROC_EXIT

End Function

'Zwei Bilder Image1 und Image 2 mischen
'delta:     Überblendfaktor von 0...1. Umso höher, desto stärker tritt Image1 im Ergebnis auf.
'bMaxScreen:Falls True, dann hat Ergebnisbild die Größe des Bildschirms (eingepasst).
'           Ansonsten sind Breite und Höhe des Ergebnisses die jeweils maximale
'           Ausdehnung von Image1 oder Image2
Function MergeImages(ByVal Image1 As stdole.Picture, ByVal Image2 As stdole.Picture, Optional delta As Single = 0.5, Optional bMaxScreen As Boolean = True) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim lngLBitmap1 As Long
    Dim lngLBitmap2 As Long
    Dim lngLGraph As Long
    Dim lngH As Long
    Dim lngW As Long
    Dim lngH1 As Long
    Dim lngH2 As Long
    Dim lngW1 As Long
    Dim lngW2 As Long
    Dim lngImgAttr As Long
    Dim lngImgAttr2 As Long
    Dim lngHBmp As Long
    Dim arrCM As gtypColorMatrix
    Dim siz As gtypTSize
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    lngRet = GdipCreateBitmapFromHBITMAP(Image1.Handle, 0, lngLBitmap1)
    lngRet = GdipCreateBitmapFromHBITMAP(Image2.Handle, 0, lngLBitmap2)

    GdipGetImageHeight lngLBitmap1, lngH1
    GdipGetImageHeight lngLBitmap2, lngH2
    GdipGetImageWidth lngLBitmap1, lngW1
    GdipGetImageWidth lngLBitmap2, lngW2

    lngH = lngH1
    lngW = lngW1
    If lngH2 > lngH Then
        lngH = lngH2
    End If
    If lngW2 > lngW Then
        lngW = lngW2
    End If
    If bMaxScreen Then
        siz = GetScreenRes
        If siz.X < lngW Then
            lngH = lngH * siz.X / lngW
            lngW = siz.X
        End If
        If siz.Y < lngH Then
            lngW = lngW * siz.Y / lngH
            lngH = siz.Y
        End If
    End If
    lngRet = GdipCreateBitmapFromScan0(CLng(lngW), CLng(lngH), 0, &H22009, ByVal 0&, lngLbitmap)
    lngRet = GdipGetImageGraphicsContext(lngLbitmap, lngLGraph)

    lngRet = GdipCreateImageAttributes(lngImgAttr)
    lngRet = GdipCreateImageAttributes(lngImgAttr2)
    With arrCM
        .m(0, 0) = 1
        .m(1, 1) = 1
        .m(2, 2) = 1
        .m(3, 3) = delta
        .m(4, 4) = 1
    End With
    lngRet = GdipSetImageAttributesColorMatrix(lngImgAttr, ColorAdjustTypeBitmap, 1, arrCM, 0&, ColorMatrixFlagsDefault)
    arrCM.m(3, 3) = 1 - delta
    lngRet = GdipSetImageAttributesColorMatrix(lngImgAttr2, ColorAdjustTypeBitmap, 1, arrCM, 0&, ColorMatrixFlagsDefault)

    lngRet = GdipDrawImageRectRectI(lngLGraph, lngLBitmap1, (lngW - lngW1) \ 2, (lngH - lngH1) \ 2, lngW1, lngH1, 0, 0, lngW1, lngH1, UnitPixel, lngImgAttr, 0, 0)
    lngRet = GdipDrawImageRectRectI(lngLGraph, lngLBitmap2, (lngW - lngW2) \ 2, (lngH - lngH2) \ 2, lngW2, lngH2, 0, 0, lngW2, lngH2, UnitPixel, lngImgAttr2, 0, 0)

    GdipCreateHBITMAPFromBitmap lngLbitmap, lngHBmp, 0&
    Set MergeImages = BitmapToPicture(lngHBmp)

    GdipDisposeImageAttributes lngImgAttr
    GdipDisposeImage lngLbitmap
    GdipDisposeImage lngLBitmap1
    GdipDisposeImage lngLBitmap2
    GdipDeleteGraphics lngLGraph

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.MergeImages"
    Resume PROC_EXIT

End Function

'Image mit Transparenz-Kanal aus einem ohne Transparenz erstellen
'(Erzeugen eines 32bit-Bildes)
'AlphaColor:    Farbe im Bild, die transparent werden soll.
'               Falls nicht angegeben, dann wird die Farbe in der linken oberen Ecke
'               als Transparenzfarbe ermittelt.
'NEU: Falls SavePNGFile angegeben, dann wird Bild als PNG-Datei abgespeichert
Function ImageMakeAlpha(Image As StdPicture, Optional AlphaColor As Long = -1, Optional SavePNGFile As Variant) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim lngLBitmap2 As Long
    Dim lngLGraph As Long
    Dim lngH As Long
    Dim lngW As Long
    Dim lngAlfa As Long
    Dim lngImgAttr As Long
    Dim lngHBmp As Long
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If
    If Image Is Nothing Then
        Exit Function
    End If

    lngRet = GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap)

    If AlphaColor = -1 Then
        lngRet = GdipBitmapGetPixel(lngLbitmap, 0, 0, lngAlfa)
        AlphaColor = lngAlfa
    End If

    GdipGetImageHeight lngLbitmap, lngH
    GdipGetImageWidth lngLbitmap, lngW

    lngRet = GdipCreateBitmapFromScan0(CLng(lngW), CLng(lngH), 0, PixelFormat32bppARGB, ByVal 0&, lngLBitmap2)
    lngRet = GdipGetImageGraphicsContext(lngLBitmap2, lngLGraph)
    lngRet = GdipGraphicsClear(lngLGraph, &H0)

    lngRet = GdipCreateImageAttributes(lngImgAttr)
    lngRet = GdipSetImageAttributesColorKeys(lngImgAttr, ColorAdjustTypeBitmap, 1&, ByVal AlphaColor, ByVal AlphaColor)
    lngRet = GdipDrawImageRectRectI(lngLGraph, lngLbitmap, 0, 0, lngW, lngH, 0, 0, lngW, lngH, UnitPixel, lngImgAttr, 0, 0)

    If Not IsMissing(SavePNGFile) Then
        Dim TEncoder As GUID
        Dim TParams As mtypEncoderParameters

        CLSIDFromString StrPtr("{557CF406-1A04-11D3-9A73-0000F81EF32E}"), TEncoder
        'lngRet = GdipSaveImageToFile(lngLBitmap2, StrPtr(SavePNGFile), TEncoder, TParams)
        'If lngRet <> 0 Then
        '    MsgBox VerboseGDIPLusError(lngRet), vbExclamation, "Speichern von " & SavePNGFile & " schlug fehl:"
        'End If
    End If

    GdipCreateHBITMAPFromBitmap lngLBitmap2, lngHBmp, 0&
    Set ImageMakeAlpha = BitmapToPicture(lngHBmp)

    GdipDisposeImageAttributes lngImgAttr
    GdipDisposeImage lngLbitmap
    GdipDisposeImage lngLBitmap2
    GdipDeleteGraphics lngLGraph

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.ImageMakeAlpha"
    Resume PROC_EXIT

End Function

'Bild 2 mit Transparenz in Bild 1 einblenden
'ImageMain:     Hauptbild
'ImageOverlay:  Einzublendenes Bild; muss kleiner sein als Hauptbild! (Sonst wird Ergebnis=Nothing)
'alpha:         Grad der Transparenz von 0...1 (0=nicht transparent)
'AlphaColor:    Farbe in Bild 2, die tranparent werden soll. Falls angegeben, dann
'               wird Parameter alpha außer Kraft gesetzt!
'x,y:           Position in Pixel, an der linke obere Ecke von Bild 2 in Bild1 eingeblendet wird
'Bsp.: SaveImage(OverlayImages(LoadPicture("e:\sascha2.bmp"),LoadPicture("e:\dev_email.bmp"),0.6,10,500,0&),"e:\overlay.jpg",pictypeJPG )
Function OverlayImages(ByVal ImageMain As stdole.Picture, ByVal ImageOverlay As stdole.Picture, ByVal alpha As Single, X As Long, Y As Long, Optional AlphaColor As Long = -1) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLBitmap1 As Long
    Dim lngLBitmap2 As Long
    Dim lngLGraph As Long
    Dim lngH1 As Long
    Dim lngH2 As Long
    Dim lngW1 As Long
    Dim lngW2 As Long
    Dim lngImgAttr As Long
    Dim lngImgAttr2 As Long
    Dim lngHBmp As Long
    Dim arrCM As gtypColorMatrix
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    lngRet = GdipCreateBitmapFromHBITMAP(ImageMain.Handle, 0, lngLBitmap1)
    lngRet = GdipCreateBitmapFromHBITMAP(ImageOverlay.Handle, 0, lngLBitmap2)

    GdipGetImageHeight lngLBitmap1, lngH1
    GdipGetImageHeight lngLBitmap2, lngH2
    GdipGetImageWidth lngLBitmap1, lngW1
    GdipGetImageWidth lngLBitmap2, lngW2

    If (lngW2 > lngW1) Or (lngH2 > lngH1) Then
        GdipDisposeImage lngLBitmap1
        GdipDisposeImage lngLBitmap2
        Exit Function
    End If

    lngRet = GdipGetImageGraphicsContext(lngLBitmap1, lngLGraph)

    lngRet = GdipCreateImageAttributes(lngImgAttr)
    With arrCM
        .m(0, 0) = 1
        .m(1, 1) = 1
        .m(2, 2) = 1
        .m(3, 3) = alpha
        .m(4, 4) = 1
    End With
    lngRet = GdipSetImageAttributesColorMatrix(lngImgAttr, ColorAdjustTypeBitmap, 1, arrCM, 0&, ColorMatrixFlagsDefault)

    If AlphaColor > -1 Then
        lngRet = GdipCreateImageAttributes(lngImgAttr2)
        lngRet = GdipSetImageAttributesColorKeys(lngImgAttr2, ColorAdjustTypeBitmap, 1&, ByVal AlphaColor, ByVal AlphaColor)
    End If

    '    ret = GdipSetCompositingQuality(lGraph, ByVal 3&)
    lngRet = GdipDrawImageRectRectI(lngLGraph, lngLBitmap2, X, Y, lngW2, lngH2, 0, 0, lngW2, lngH2, UnitPixel, IIf(AlphaColor > -1, lngImgAttr2, lngImgAttr), 0, 0)

    GdipCreateHBITMAPFromBitmap lngLBitmap1, lngHBmp, 0&
    Set OverlayImages = BitmapToPicture(lngHBmp)

    GdipDisposeImageAttributes lngImgAttr
    GdipDisposeImageAttributes lngImgAttr2
    GdipDisposeImage lngLBitmap1
    GdipDisposeImage lngLBitmap2
    GdipDeleteGraphics lngLGraph

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.OverlayImages"
    Resume PROC_EXIT

End Function

Function GetImageSize(ByVal Image As stdole.Picture) As gtypTSize

    On Error GoTo PROC_ERR

    Dim lngRet As Long
    Dim lngLbitmap As Long
    Dim X As Long
    Dim Y As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If
    If Image Is Nothing Then
        Exit Function
    End If
    lngRet = GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap)
    If lngRet = 0 Then
        GdipGetImageHeight lngLbitmap, Y
        GdipGetImageWidth lngLbitmap, X
        GetImageSize.X = CDbl(X)
        GetImageSize.Y = CDbl(Y)
        GdipDisposeImage lngLbitmap
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.GetImageSize"
    Resume PROC_EXIT

End Function

Function SaveImage(ByRef Image As StdPicture, sFile As String, PicType As gePicFileType, Optional Quality As Byte = 80) As Boolean

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim TEncoder As GUID
    Dim lngRet As Long
    Dim TParams As mtypEncoderParameters
    Dim strSType As String

    If PicType = pictypeICO Then
        MsgBox "Speichern im ICO-Format nicht unterstützt.", vbCritical, "mdlGDIPLUS/SaveImage"
        Exit Function
    End If

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    If GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap) = 0 Then

        Dim lngFpx As Long
        lngRet = GdipGetImagePixelFormat(lngLbitmap, lngFpx)
        Debug.Print Hex(lngFpx)

        Select Case PicType
            Case pictypeBMP
                strSType = "{557CF400-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypeGIF
                strSType = "{557CF402-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypePNG
                strSType = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypeJPG
                strSType = "{557CF401-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypeTIF
                strSType = "{557cf405-1a04-11d3-9a73-0000f81ef32e}"
        End Select

        CLSIDFromString StrPtr(strSType), TEncoder
        TParams.count = 0
        Select Case PicType
            Case pictypeJPG
                TParams.count = 1
                With TParams.Parameter    ' Quality
                    CLSIDFromString StrPtr("{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}"), .UUID
                    .NumberOfValues = 1
                    .type = 4
                    .value = VarPtr(CLng(Quality))
                End With
            Case pictypeGIF
                Dim TPalette As gtypColorPalette

                TParams.count = 1

                TPalette.count = 256
                TPalette.flags = PaletteFlagsHasAlpha
                lngRet = GdipInitializePalette(ByVal VarPtr(TPalette), PaletteTypeOptimal, 256&, 0&, lngLbitmap)
                If lngRet = 0 Then
                    lngRet = GdipBitmapConvertFormat(lngLbitmap, pixelFormat8bppIndexed, DitherTypeErrorDiffusion, PaletteTypeOptimal, TPalette, 0)
                End If
            Case pictypeTIF
                TParams.count = 1
                With TParams.Parameter  'Kompression
                    CLSIDFromString StrPtr("{E09D739D-CCD4-44EE-8EBA-3FBF8BE4FC58}"), .UUID
                    .NumberOfValues = 1
                    .type = 4
                    .value = VarPtr(2&)     'LZW-Kompression; Andere Werte: RLE=5; CCITT3=3; CCITT4=4
                End With
        End Select

        lngRet = GdipSaveImageToFile(lngLbitmap, StrPtr(sFile), TEncoder, TParams)
        GdipDisposeImage lngLbitmap
        SaveImage = (Dir(sFile) <> "")
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.SaveImage"
    Resume PROC_EXIT

End Function

'Rahmen in einem Bild erstellen (mit Farbverlauf)
'Color1= Außenfarbe
'Color2 = Innenfarbe
'FrameWidth= Rahmenbreite in Pixel
'Bsp: SaveImage(ImageDrawFrame(LoadPicture("e:\sascha2.bmp"),rgb(0,0,0),rgb(255,255,255),20), "e:\sascha2_blue.jpg", pictypeJPG)
Function ImageDrawFrame(Image As StdPicture, Optional color1 As Long, Optional color2 As Long, Optional FrameWidth As Long = 1) As StdPicture
    Dim lngLbitmap As Long
    Dim lngLBM As Long
    Dim lngHBitmap As Long
    Dim lngLGraph As Long
    Dim RCT As gtypRECTL
    Dim BD As gtypBitmapData
    Dim lngH As Long
    Dim lngW As Long
    Dim X As Long
    Dim Y As Long
    Dim alngBytes() As Long
    Dim lngI As Long
    Dim lngJ As Long
    Dim lngD As Long
    Dim dblDD As Double
    Dim alngCol() As Long
    Dim TRGB1 As mtypT_RGB
    Dim TRGB2 As mtypT_RGB
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    If GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap) = 0 Then
        lngRet = GdipGetImageWidth(lngLbitmap, lngW)
        lngRet = GdipGetImageHeight(lngLbitmap, lngH)
        lngW = lngW + FrameWidth * 2
        lngH = lngH + FrameWidth * 2
        With RCT
            .Left = 0
            .Top = lngH  'Vertauscht!!
            .Right = lngW
            .Bottom = 0    'Vertauscht!!
            ReDim alngBytes(lngW, lngH)
        End With
        With BD
            .Width = lngW
            .Height = lngH
            .PixelFormat = PixelFormat32bppARGB
            .stride = 4 * CLng(.Width + 1)
            .scan0 = VarPtr(alngBytes(0, 0))
        End With

        lngRet = GdipCreateBitmapFromScan0(CLng(lngW), CLng(lngH), 0, PixelFormat32bppARGB, ByVal 0&, lngLBM)
        lngRet = GdipGetImageGraphicsContext(lngLBM, lngLGraph)
        lngRet = GdipGraphicsClear(lngLGraph, &HFFFFFFFF)

        lngRet = GdipBitmapLockBits(lngLBM, RCT, ImageLockModeRead Or ImageLockModeUserInputBuf Or ImageLockModeWrite, PixelFormat32bppARGB, BD)

        ReDim alngCol(FrameWidth)
        TRGB1 = UnRGB(color1)
        TRGB2 = UnRGB(color2)
        For lngD = 1 To FrameWidth
            dblDD = 1 + (FrameWidth - 1) * (((lngD - 1) / (FrameWidth - 1)) ^ 1.2)
            alngCol(lngD) = RGB2ARGB(RGB(TRGB1.Red * ((dblDD - 1) / (FrameWidth - 1)) + TRGB2.Red * ((FrameWidth - dblDD) / (FrameWidth - 1)), TRGB1.Green * ((dblDD - 1) / (FrameWidth - 1)) + TRGB2.Green * ((FrameWidth - dblDD) / (FrameWidth - 1)), TRGB1.Blue * ((dblDD - 1) / (FrameWidth - 1)) + TRGB2.Blue * ((FrameWidth - dblDD) / (FrameWidth - 1))))
        Next lngD
        On Error Resume Next
        For lngD = 1 To FrameWidth
            For X = lngD To lngW - lngD
                alngBytes(X, lngD) = alngCol(lngD)
                alngBytes(X, lngH - lngD) = alngCol(lngD)
            Next X
            For Y = lngD To lngH - lngD
                alngBytes(lngD, Y) = alngCol(lngD)
                alngBytes(lngW - lngD, Y) = alngCol(lngD)
            Next Y
        Next lngD

        lngRet = GdipBitmapUnlockBits(lngLBM, BD)
        lngRet = GdipDrawImageRect(lngLGraph, lngLbitmap, FrameWidth, FrameWidth, lngW - FrameWidth * 2, lngH - FrameWidth * 2)

        lngRet = GdipCreateHBITMAPFromBitmap(lngLBM, lngHBitmap, 0)
        Set ImageDrawFrame = BitmapToPicture(lngHBitmap)
        GdipDisposeImage lngLbitmap
        GdipDisposeImage lngLBM
        GdipDeleteGraphics lngLGraph

    End If

    Erase alngBytes()

End Function

'Bild weichzeichnen
'Image: Input-Bild
'BlurRadius: Radius der Verzeichnung von 0...255
Function BlurImage(Image As StdPicture, BlurRadius As Long) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim lngHBitmap As Long
    Dim lngIEffect As Long
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    If GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap) = 0 Then
        lngRet = GdipCreateHBITMAPFromBitmap(lngLbitmap, lngHBitmap, 0)
        lngIEffect = CreateEffect(BlurEffect)
        If lngIEffect <> 0 Then
            lngRet = SetBlurParameters(lngIEffect, BlurRadius)
            If lngRet = 0 Then
                lngRet = GdipBitmapApplyEffect(lngLbitmap, lngIEffect, 0, 0, 0, 0)
            End If
            If lngRet = 0 Then
                lngRet = GdipDeleteEffect(lngIEffect)
            End If
            lngRet = GdipCreateHBITMAPFromBitmap(lngLbitmap, lngHBitmap, 0)
            Set BlurImage = BitmapToPicture(lngHBitmap)
            GdipDisposeImage lngLbitmap
        End If
    End If
    ShutDownGDIP

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.BlurImage"
    Resume PROC_EXIT

End Function

'Kontrast und Helligkeit eines Bildes einstellen
'Brightness: Helligkeit von -255 bis 255; 0=unverändert
'Contrast:   Kontrast von -255 bis 255; 0 = unverändert
Function BrightnessContrast(Image As StdPicture, Optional Brightness As Long, Optional Contrast As Long) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim lngHBitmap As Long
    Dim lngIEffect As Long
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    lngRet = GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap)

    lngIEffect = CreateEffect(BrightnessContrastEffect)
    If lngIEffect <> 0 Then
        lngRet = SetBrightnessContrastParameters(lngIEffect, Brightness, Contrast)
        If lngRet = 0 Then
            GdipBitmapApplyEffect lngLbitmap, lngIEffect, 0, 0, 0, 0
        End If
        lngRet = GdipDeleteEffect(lngIEffect)
        GdipCreateHBITMAPFromBitmap lngLbitmap, lngHBitmap, 0&
        Set BrightnessContrast = BitmapToPicture(lngHBitmap)
    End If

    GdipDisposeImage lngLbitmap

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.BrightnessContrast"
    Resume PROC_EXIT

End Function

'Farbsättigung einstellen
'Image: Input-Bild
'Saturation: Sättigungswert von -100...+100; 0 = unverändert; -100 = schwarz-weiß
Function Saturation(Image As StdPicture, lSaturation As Long) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim lngHBitmap As Long
    Dim lngIEffect As Long
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    If GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap) = 0 Then
        lngRet = GdipCreateHBITMAPFromBitmap(lngLbitmap, lngHBitmap, 0)
        lngIEffect = CreateEffect(CLng(HueSaturationEffect))
        If lngIEffect <> 0 Then
            lngRet = SetSaturationParameters(lngIEffect, lSaturation)
            If lngRet = 0 Then
                lngRet = GdipBitmapApplyEffect(lngLbitmap, lngIEffect, 0, 0, 0, 0)
            End If
            If lngRet = 0 Then
                lngRet = GdipDeleteEffect(lngIEffect)
            End If
            lngRet = GdipCreateHBITMAPFromBitmap(lngLbitmap, lngHBitmap, 0)
            Set Saturation = BitmapToPicture(lngHBitmap)
            GdipDisposeImage lngLbitmap
        End If
    End If
    ShutDownGDIP

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.Saturation"
    Resume PROC_EXIT

End Function

Function ArrayFromPicture(ByVal Image As stdole.Picture, PicType As gePicFileType, Optional Quality As Byte = 80) As Byte()

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim TEncoder As GUID
    Dim lngRet As Long
    Dim TParams As mtypEncoderParameters
    Dim strSType As String
    Dim IStm As stdole.IUnknown

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    If GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap) = 0 Then
        Select Case PicType    'CLSID des GDIP-Format-Encoders wählen:
            Case pictypeBMP
                strSType = "{557CF400-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypeGIF
                strSType = "{557CF402-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypePNG
                strSType = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypeJPG
                strSType = "{557CF401-1A04-11D3-9A73-0000F81EF32E}"
            Case pictypeTIF
                strSType = "{557cf405-1a04-11d3-9a73-0000f81ef32e}"
        End Select
        CLSIDFromString StrPtr(strSType), TEncoder

        TParams.count = 0
        Select Case PicType
            Case pictypeJPG
                TParams.count = 1
                With TParams.Parameter
                    CLSIDFromString StrPtr("{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}"), .UUID
                    .NumberOfValues = 1
                    .type = 4
                    .value = VarPtr(Quality)
                End With
            Case pictypeGIF
                Dim TPalette As gtypColorPalette

                TParams.count = 1
                TPalette.count = 256
                TPalette.flags = PaletteFlagsHasAlpha
                lngRet = GdipInitializePalette(ByVal VarPtr(TPalette), PaletteTypeOptimal, 256&, 0&, lngLbitmap)
                If lngRet = 0 Then
                    Call GdipBitmapConvertFormat(lngLbitmap, pixelFormat8bppIndexed, DitherTypeErrorDiffusion, PaletteTypeOptimal, TPalette, 0)
                End If
            Case pictypeTIF
                TParams.count = 1
                With TParams.Parameter
                    CLSIDFromString StrPtr("{E09D739D-CCD4-44EE-8EBA-3FBF8BE4FC58}"), .UUID
                    .NumberOfValues = 1
                    .type = 4
                    .value = VarPtr(2&)
                End With
        End Select

        lngRet = CreateStreamOnHGlobal(0&, 1, IStm)    'Stream erzeugen
        lngRet = GdipSaveImageToStream(lngLbitmap, IStm, TEncoder, TParams)
        If lngRet = 0 Then
            Dim lngHMem As Long
            Dim lngLSize As Long
            Dim lngLpMem As Long
            Dim abytBData() As Byte

            lngRet = GetHGlobalFromStream(IStm, lngHMem)    'Speicher-Handle aus Stream erhalten
            If lngRet = 0 Then
                lngLSize = GlobalSize(lngHMem)
                lngLpMem = GlobalLock(lngHMem)    'Zugriff auf Speicher erhalten
                ReDim abytBData(lngLSize - 1)    'Array entspr. dimensionieren
                CopyMemory abytBData(0), ByVal lngLpMem, lngLSize
                GlobalUnlock lngHMem   'Speicher wieder entsperren
                ArrayFromPicture = abytBData   'Ergebnis
            End If

            Set IStm = Nothing  'Stream löschen
        End If

        GdipDisposeImage lngLbitmap    'GDIP-Image-Speicher freigeben
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.ArrayFromPicture"
    Resume PROC_EXIT

End Function

Public Function ArrayToPicture(ByRef PicBin() As Byte) As stdole.Picture

    On Error GoTo PROC_ERR

    Dim IStm As stdole.IUnknown
    Dim lngSize As Long
    Dim lngHMem As Long
    Dim lngLpMem As Long
    Dim lngLbitmap As Long
    Dim lngHBmp As Long
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If

    lngSize = UBound(PicBin) + 1
    lngHMem = GlobalAlloc(2, lngSize)     'Speicher im RAM allozieren (Größe wie Array)
    If lngHMem = 0 Then
        Exit Function
    End If
    lngLpMem = GlobalLock(lngHMem)        'Speicher sperren
    If lngLpMem <> 0 Then
        MoveMemory ByVal lngLpMem, PicBin(0), lngSize     'Array in Speicherblock übertragen
        GlobalUnlock lngHMem                           'Speicher wieder entsperren
        lngRet = CreateStreamOnHGlobal(lngHMem, 0, IStm)  'Stream erzeugen aus Speicherblock
        If lngRet = 0 Then                             'OK, GDIP-Routine starten:
            lngRet = GdipLoadImageFromStream(IStm, lngLbitmap)
            If lngRet = 0 Then
                GdipCreateHBITMAPFromBitmap lngLbitmap, lngHBmp, 0&
                If lngHBmp <> 0 Then
                    Set ArrayToPicture = BitmapToPicture(lngHBmp)
                End If
            End If
            GdipDisposeImage lngLbitmap
        End If
        GlobalFree lngHMem
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.ArrayToPicture"
    Resume PROC_EXIT

End Function

Private Function CreateEffect(lEffect As geEffects) As Long

    On Error GoTo PROC_ERR

    Dim strSGUID As String
    Dim lngData1 As Long
    Dim lngData2 As Long
    Dim lngData3 As Long
    Dim lngData4 As Long

    Select Case lEffect
        Case geEffects.BlurEffect
            strSGUID = "633C80A4-1843-482b-9EF2-BE2834C5FDD4"
        Case geEffects.BrightnessContrastEffect
            strSGUID = "D3A1DBE1-8EC4-4c17-9F4C-EA97AD1C343D"
        Case geEffects.ColorBalanceEffect
            strSGUID = "537E597D-251E-48da-9664-29CA496B70F8"
        Case geEffects.ColorCurveEffect
            strSGUID = "DD6A0022-58E4-4a67-9D9B-D48EB881A53D"
        Case geEffects.ColorLUTEffect
            strSGUID = "A7CE72A9-0F7F-40d7-B3CC-D0C02D5C3212"
        Case geEffects.ColorMatrixEffect
            strSGUID = "718F2615-7933-40e3-A511-5F68FE14DD74"
        Case geEffects.HueSaturationEffect
            strSGUID = "8B2DD6C3-EB07-4d87-A5F0-7108E26A9C5F"
        Case geEffects.LevelEffect
            strSGUID = "99C354EC-2A31-4f3a-8C34-17A803B33A25"
        Case geEffects.RedEyeCorrectionEffect
            strSGUID = "74D29D05-69A4-4266-9549-3CC52836B632"
        Case geEffects.SharpenEffect
            strSGUID = "63CBF3EE-C526-402c-8F71-62C540BF5142"
        Case geEffects.TintEffect
            strSGUID = "1077AF00-2848-4441-9489-44AD4C2D7A2C"
        Case Else
            Exit Function
    End Select

    strSGUID = Replace(strSGUID, "-", "")
    lngData1 = Val("&H" & Left(strSGUID, 8))
    lngData2 = Val("&H" & Mid(strSGUID, 13, 4) & Mid(strSGUID, 9, 4))
    lngData3 = Val("&H" & Mid(strSGUID, 23, 2) & Mid(strSGUID, 21, 2) & Mid(strSGUID, 19, 2) & Mid(strSGUID, 17, 2))
    lngData4 = Val("&H" & Mid(strSGUID, 31, 2) & Mid(strSGUID, 29, 2) & Mid(strSGUID, 27, 2) & Mid(strSGUID, 25, 2))

    Call GdipCreateEffect(lngData1, lngData2, lngData3, lngData4, CreateEffect)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.CreateEffect"
    Resume PROC_EXIT

End Function

Private Function SetSharpenParameters(iEffect As Long, ByVal Radius As Single, ByVal Amount As Single) As Long

    On Error GoTo PROC_ERR

    Dim ep As mtypSharpenParameters

    ep.Radius = Radius    ' 0 bis 255
    ep.Amount = Amount    ' 0 bis 100
    SetSharpenParameters = GdipSetEffectParameters(iEffect, ep, Len(ep))

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.SetSharpenParameters"
    Resume PROC_EXIT

End Function

Private Function SetBlurParameters(iEffect As Long, ByVal Radius As Single) As Long

    On Error GoTo PROC_ERR

    Dim ep As mtypBlurParameters

    ep.Radius = Radius    ' 0 bis 255
    ep.ExpandEdges = 1
    SetBlurParameters = GdipSetEffectParameters(iEffect, ep, Len(ep))

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.SetBlurParameters"
    Resume PROC_EXIT

End Function

Private Function SetBrightnessContrastParameters(iEffect As Long, ByVal brightnessLevel As Long, ByVal contrastLevel As Long) As Long

    On Error GoTo PROC_ERR

    Dim ep As mtypBrightnessContrastParameters

    ep.brightnessLevel = brightnessLevel    ' -255 bis 255
    ep.contrastLevel = contrastLevel        ' -255 bis 255
    SetBrightnessContrastParameters = GdipSetEffectParameters(iEffect, ep, Len(ep))

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.SetBrightnessContrastParameters"
    Resume PROC_EXIT

End Function

Private Function SetSaturationParameters(iEffect As Long, lSaturation As Long)

    On Error GoTo PROC_ERR

    Dim ep As mtypHueSaturationLightnessParameters

    ep.saturationLevel = lSaturation    '-100 bis +100
    ep.hueLevel = 0
    ep.lightnessLevel = 0
    SetSaturationParameters = GdipSetEffectParameters(iEffect, ep, Len(ep))

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.SetSaturationParameters"
    Resume PROC_EXIT

End Function

'System-Icon zu einem Dateityp als Picture erhalten
Public Function GetIconPic(sFilename As String) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLIcon As Long

    lngLIcon = ExtractAssociatedIcon(0, sFilename, 1)
    If lngLIcon <> 0 Then
        Set GetIconPic = BitmapToPicture(lngLIcon, True)
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.GetIconPic"
    Resume PROC_EXIT

End Function

Public Function GetScreenRes() As gtypTSize

    On Error GoTo PROC_ERR

    Dim r As gtypRect
    Call GetClientRect(GetDesktopWindow, r)
    GetScreenRes.X = r.Right
    GetScreenRes.Y = r.Top

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.GetScreenRes"
    Resume PROC_EXIT

End Function

Function BitmapToPicture(ByVal hBmp As Long, Optional bIsIcon As Boolean = False) As stdole.Picture

    On Error GoTo PROC_ERR

    Dim TPicConv As mtypPICTDESC
    Dim UID As GUID

    With TPicConv
        If bIsIcon Then
            .cbSizeOfStruct = 16
            .PicType = 3    'PicType Icon
        Else
            .cbSizeOfStruct = Len(TPicConv)
            .PicType = 1    'PicType Bitmap
        End If
        .hImage = hBmp
    End With

    CLSIDFromString StrPtr(gcUID_IPicture), UID
    OleCreatePictureIndirect TPicConv, UID, True, BitmapToPicture

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.BitmapToPicture"
    Resume PROC_EXIT

End Function

Private Function ColorSetAlpha(ByVal lColor As Long, ByVal alpha As Byte) As Long

    On Error GoTo PROC_ERR

    Dim bytestruct As gtypCOLORBYTES
    Dim result As gtypCOLORLONG

    result.longval = lColor
    LSet bytestruct = result

    bytestruct.AlphaByte = alpha

    LSet result = bytestruct
    ColorSetAlpha = result.longval

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.ColorSetAlpha"
    Resume PROC_EXIT

End Function

Private Function GetRGBFromGDIP(ByVal lColor As Long) As Long

    On Error GoTo PROC_ERR

    Dim argb As gtypCOLORBYTES
    CopyMemory argb, lColor, 4
    GetRGBFromGDIP = RGB(argb.RedByte, argb.GreenByte, argb.BlueByte)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.GetRGBFromGDIP"
    Resume PROC_EXIT

End Function

Private Function RGB2ARGB(ByVal lColor As Long) As Long

    On Error GoTo PROC_ERR

    Dim rgbq As gtypRGBQUAD
    Dim bytestruct As gtypCOLORBYTES

    CopyMemory rgbq, lColor, 4

    With bytestruct
        .AlphaByte = 255
        .BlueByte = rgbq.rgbRed
        .GreenByte = rgbq.rgbGreen
        .RedByte = rgbq.rgbBlue
    End With
    CopyMemory RGB2ARGB, bytestruct, 4

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.RGB2ARGB"
    Resume PROC_EXIT

End Function

Public Function UnRGB(lRGB As Long) As mtypT_RGB

    On Error GoTo PROC_ERR

    UnRGB.Red = (lRGB And 255)
    UnRGB.Green = (lRGB And 65280) \ 256
    UnRGB.Blue = lRGB \ 65536

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.UnRGB"
    Resume PROC_EXIT

End Function

Public Function RGBToHLS(lRGB As Long) As gtypT_HLS

    On Error GoTo PROC_ERR

    Dim intH As Integer
    Dim intL As Integer
    Dim intS As Integer
    Call ColorRGBToHLS(lRGB, intH, intL, intS)
    With RGBToHLS
        .hue = intH
        .Luminance = intL
        .Saturation = intS
    End With

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.RGBToHLS"
    Resume PROC_EXIT

End Function

Public Function HLSToRGB(H As Integer, l As Integer, s As Integer) As Long

    On Error GoTo PROC_ERR

    HLSToRGB = ColorHLSToRGB(H, l, s)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.HLSToRGB"
    Resume PROC_EXIT

End Function

Public Function LightenColor(lRGB As Long, Factor As Double) As Long

    On Error GoTo PROC_ERR

    Dim TCol As gtypT_HLS
    TCol = RGBToHLS(lRGB)
    TCol.Luminance = TCol.Luminance * Factor
    If TCol.Luminance > 240 Then
        TCol.Luminance = 240
    End If
    LightenColor = HLSToRGB(TCol.hue, TCol.Luminance, TCol.Saturation)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.LightenColor"
    Resume PROC_EXIT

End Function

'--------------------------------------------------------------------------------------------------
'Hilfsfunktionen

Function GetSpecFolder(id As Long) As String
    Dim objOShell As Object
    Dim objOFld As Object

    On Error Resume Next
    Set objOShell = CreateObject("Shell.Application.1")
    Set objOFld = objOShell.Namespace(CLng(id))
    GetSpecFolder = objOFld.Self.Path
    Set objOFld = Nothing
    Set objOShell = Nothing
End Function

Function GetFileExt(sFile As String) As String

    On Error GoTo PROC_ERR

    GetFileExt = Mid(sFile, InStrRev(sFile, ".") + 1)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.GetFileExt"
    Resume PROC_EXIT

End Function

Private Function VerboseGDIPLusError(ErrNo As Long) As String

    On Error GoTo PROC_ERR

    Dim strSErr As String

    Select Case ErrNo
        Case gePStatus.Aborted
            strSErr = "Aufruf wurde abgebrochen"
        Case gePStatus.AccessDenied
            strSErr = "Zugriff auf Datei gesperrt"
        Case gePStatus.FileNotFound
            strSErr = "Datei nicht gefunden"
        Case gePStatus.FontFamilyNotFound
            strSErr = "Font-Familie nicht gefunden oder nicht installiert"
        Case gePStatus.FontStyleNotFound
            strSErr = "Font-Style für die Font-Familie nicht vorhanden"
        Case gePStatus.GdiplusNotInitialized
            strSErr = "GDIPlLus ist nicht initialisiert"
        Case gePStatus.GenericError
            strSErr = "Ungültiger Methodenaufruf"
        Case gePStatus.InsufficientBuffer
            strSErr = "Nicht ausreichend Speicher allozierbar"
        Case gePStatus.InvalidParameter
            strSErr = "Falscher Parameter"
        Case gePStatus.NotImplemented
            strSErr = "Unbekannte Methode"
        Case gePStatus.NotTrueTypeFont
            strSErr = "Übergebener Font ist kein TrueType Font"
        Case gePStatus.ObjectBusy
            strSErr = "Objekt durch anderen Thread gesperrt (Objekt in Bearbeitung)"
        Case gePStatus.OutOfMemory
            strSErr = "Unzureichender Speicher für Operation"
        Case gePStatus.PropertyNotFound
            strSErr = "Angesprochene Eigenschaft nicht gefunden"
        Case gePStatus.PropertyNotSupported
            strSErr = "Nicht unterstützte Eigenschaft angesprochen"
        Case gePStatus.UnknownImageFormat
            strSErr = "Nicht unterstütztes Bildformat"
        Case gePStatus.UnsupportedGdiplusVersion
            strSErr = "Inkompatible Version von GDIPlus"
        Case gePStatus.ValueOverflow
            strSErr = "Überlauf bei Operation"
        Case gePStatus.Win32Error
            strSErr = "Von Win32 weitergereichter Fehler"
        Case gePStatus.WrongState
            strSErr = "Status des aufgerufenen Objekts verbietet Operation"
        Case Else
            strSErr = "Unbekannter Fehler"
    End Select
    VerboseGDIPLusError = strSErr

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.VerboseGDIPLusError"
    Resume PROC_EXIT

End Function

Function MaskFromPicture(ByVal Image As StdPicture, Optional TransColor As Variant) As StdPicture

    On Error GoTo PROC_ERR

    Dim lngLbitmap As Long
    Dim lngHBitmap As Long
    Dim lngW As Long
    Dim lngH As Long
    Dim alngBytes() As Long
    Dim BD As gtypBitmapData
    Dim RCT As gtypRECTL
    Dim X As Long
    Dim Y As Long
    Dim lngAlphaColor  As Long
    Dim lngRet As Long

    If mlngLGDIP = 0 Then
        InitGDIP
        If mlngLGDIP = 0 Then
            Exit Function
        End If
    End If
    lngRet = GdipCreateBitmapFromHBITMAP(Image.Handle, 0, lngLbitmap)
    If lngRet = 0 Then
        lngRet = GdipGetImageWidth(lngLbitmap, lngW)
        lngRet = GdipGetImageHeight(lngLbitmap, lngH)
        With RCT
            .Left = 0
            .Top = lngH
            .Right = lngW
            .Bottom = 0
        End With
        ReDim alngBytes(lngW, lngH)
        With BD
            .Width = lngW
            .Height = lngH
            .PixelFormat = PixelFormat32bppARGB
            .stride = 4 * CLng(.Width + 1)
            .scan0 = VarPtr(alngBytes(0, 0))
        End With
        lngRet = GdipBitmapLockBits(lngLbitmap, RCT, ImageLockModeRead Or ImageLockModeUserInputBuf Or ImageLockModeWrite, PixelFormat32bppARGB, BD)
        If IsMissing(TransColor) Then
            lngAlphaColor = alngBytes(0, 0)
        Else
            lngAlphaColor = CLng(TransColor)
        End If
        For X = 0 To lngW
            For Y = 0 To lngH
                If alngBytes(X, Y) = lngAlphaColor Then
                    alngBytes(X, Y) = &HFFFFFF
                Else
                    alngBytes(X, Y) = &H0
                End If
            Next Y
        Next X

        lngRet = GdipBitmapUnlockBits(lngLbitmap, BD)
        GdipCreateHBITMAPFromBitmap lngLbitmap, lngHBitmap, 0&
        Set MaskFromPicture = BitmapToPicture(lngHBitmap)
        GdipDisposeImage lngLbitmap
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOGL2007.MaskFromPicture"
    Resume PROC_EXIT

End Function

