VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsCopia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

' Class      : CScreenCapture
' Description: Code for capturing windows and forms to a picture
' Source     : Total VB SourceBook 6
'

Private Type PALETTEENTRY
    peRed As Byte
    peGreen As Byte
    peBlue As Byte
    peFlags As Byte
End Type

Private Type LOGPALETTE
    palVersion As Integer
    palNumEntries As Integer
    palPalEntry(255) As PALETTEENTRY
End Type

Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Private Const RASTERCAPS As Long = 38
Private Const RC_PALETTE As Long = &H100
Private Const SIZEPALETTE As Long = 104

Private Type rect
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type PictureBMP
    Size As Long
    Type As Long
        lnghBMP As Long
        lnghPal As Long
        Reserved As Long
    End Type
    
    Private Declare Function CreateCompatibleDC _
    Lib "GDI32" _
    (ByVal hdc As Long) _
    As Long
    
    Private Declare Function CreateCompatibleBitmap _
    Lib "GDI32" _
    (ByVal hdc As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long) _
    As Long
    
    Private Declare Function GetDeviceCaps _
    Lib "GDI32" _
    (ByVal hdc As Long, _
    ByVal iCapabilitiy As Long) _
    As Long
    
    Private Declare Function GetSystemPaletteEntries _
    Lib "GDI32" _
    (ByVal hdc As Long, _
    ByVal wStartIndex As Long, _
    ByVal wNumEntries As Long, _
    lpPaletteEntries As PALETTEENTRY) _
    As Long
    
    Private Declare Function CreatePalette Lib "GDI32" (lpLogPalette As LOGPALETTE) As Long
    
    Private Declare Function SelectObject Lib "GDI32" (ByVal hdc As Long, ByVal hObject As Long) As Long
    
    Private Declare Function BitBlt Lib "GDI32" (ByVal hDCDest As Long, ByVal XDest As Long, ByVal YDest As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal lnghdcSrc As Long, ByVal XSrc As Long, ByVal YSrc As Long, ByVal dwRop As Long) As Long
    
    Private Declare Function DeleteDC Lib "GDI32" (ByVal hdc As Long) As Long
    
    Private Declare Function GetForegroundWindow Lib "user32" () As Long
    
    Private Declare Function SelectPalette Lib "GDI32" (ByVal hdc As Long, _
    ByVal lnghPalette As Long, _
    ByVal bForceBackground As Long) _
    As Long
    
    Private Declare Function RealizePalette _
    Lib "GDI32" _
    (ByVal hdc As Long) _
    As Long
    
    Private Declare Function GetWindowDC _
    Lib "user32" _
    (ByVal hwnd As Long) _
    As Long
    
    Private Declare Function GetDC _
    Lib "user32" _
    (ByVal hwnd As Long) _
    As Long
    
    Private Declare Function GetWindowRect _
    Lib "user32" _
    (ByVal hwnd As Long, _
    lpRect As rect) _
    As Long
    
    Private Declare Function ReleaseDC _
    Lib "user32" _
    (ByVal hwnd As Long, _
    ByVal hdc As Long) _
    As Long
    
    Private Declare Function GetDesktopWindow _
    Lib "user32" () _
    As Long
    
    Private Declare Function OleCreatePictureIndirect _
    Lib "olepro32.dll" _
    (PicDesc As PictureBMP, _
    RefIID As GUID, _
    ByVal fPictureOwnsHandle As Long, _
    IPic As IPicture) _
    As Long
    
    Public Enum EnumCaptureScreenType
        ecstScreen
        ecstForm
        ecstClient
        ecstActive
    End Enum
    
    Public Enum EnumPrintOrientation
        prorPortrait
        prorLandscape
        prorBestFit
    End Enum
    
    Private m_lngCaptureType As EnumCaptureScreenType
    Private m_frmPassed As Form
    Private m_lngPrintOrientation As EnumPrintOrientation
    Private m_picPicture As Picture
    Public X1 As Double
    Public Y1 As Double
    Public X2 As Double
    Public Y2 As Double
    
    Private Sub Class_Initialize()
        ' Comments  : Code run when the class is instantiated
        ' Parameters: None
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        On Error GoTo PROC_ERR
        
        ' Set reasonable values
        m_lngCaptureType = ecstScreen
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "Class_Initialize"
        Resume PROC_EXIT
        
    End Sub
    
    Public Property Get CaptureType() As EnumCaptureScreenType
        ' Returns : The current capture type as defined by the
        '           EnumCaptureScreenType enumerated type.
        ' Source  : Total VB SourceBook 6
        '
        CaptureType = m_lngCaptureType
        
    End Property
    
    Public Property Let CaptureType(eType As EnumCaptureScreenType)
        ' eType : Type of capture requested, as defined by the
        '         EnumCaptureScreenType enumerated type
        ' Source: Total VB SourceBook 6
        '
        m_lngCaptureType = eType
        
    End Property
    
    
    Public Property Get Form() As Form
        ' Returns: The current form object
        ' Source : Total VB SourceBook 6
        '
        Set Form = m_frmPassed
        
    End Property
    
    Public Property Set Form(frmValue As Form)
        ' frmValue: The form to use for form and client captures
        ' Source  : Total VB SourceBook 6
        '
        On Error GoTo PROC_ERR
        
        If Not frmValue Is Nothing Then
            Set m_frmPassed = frmValue
        End If
        
PROC_EXIT:
        Exit Property
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "Form"
        Resume PROC_EXIT
        
    End Property
    
    Public Property Get PictureData() As Picture
        ' Returns: The current contents of the class picture
        ' Source : Total VB SourceBook 6
        '
        On Error GoTo PROC_ERR
        
        Set PictureData = m_picPicture
        
PROC_EXIT:
        Exit Property
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "PictureData"
        Resume PROC_EXIT
        
    End Property
    
    Public Property Get PrintOrientation() As EnumPrintOrientation
        ' Returns: The current printer orientation as defined by the
        '           EnumPrintOrientation enumerated type
        ' Source : Total VB SourceBook 6
        '
        PrintOrientation = m_lngPrintOrientation
        
    End Property
    
    Public Property Let PrintOrientation(eValue As EnumPrintOrientation)
        ' eValue: Print orientation as defined by the EnumPrintOrientation
        '         enumerated type
        ' Source: Total VB SourceBook 6
        '
        m_lngPrintOrientation = eValue
        
    End Property
    
    Public Sub Capture(Optional sHnwd As Long)
        ' Comments  : Captures the object defined by the CaptureType property
        ' Parameters: None
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        On Error GoTo PROC_ERR
        
        ' Decide what to do based on the type of capture reqested
        Select Case m_lngCaptureType
            
        Case ecstActive
            
            Call CaptureActiveWindow(sHnwd)
            
        Case ecstScreen
            Call CaptureScreen
            
        Case ecstForm
            If Not m_frmPassed Is Nothing Then
                Call CaptureForm
            End If
            
        Case ecstClient
            If Not m_frmPassed Is Nothing Then
                Call CaptureClient
            End If
            
        End Select
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "Capture"
        Resume PROC_EXIT
        
    End Sub
    
    Public Sub Clear()
        ' Comments  : Clears the class picture object
        ' Parameters: None
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        On Error GoTo PROC_ERR
        
        Set m_picPicture = Nothing
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "Clear"
        Resume PROC_EXIT
        
    End Sub
    
    Public Sub PrintPicture(Prn As Printer)
        ' Comments  : Prints the current picture object
        ' Parameters: Prn - VB Printer object
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        Dim dblRatio As Double
        Dim dblPrnWidth As Double
        Dim dblPrnHeight As Double
        Dim dblPrnRatio As Double
        Dim dblPrnPicWidth As Double
        Dim dblPrnPicHeight As Double
        Const cintHighMetric As Integer = 8
        
        On Error GoTo PROC_ERR
        
        ' Set the page orientation
        Select Case m_lngPrintOrientation
            
        Case prorLandscape
            Prn.Orientation = vbPRORLandscape
            
        Case prorPortrait
            Prn.Orientation = vbPRORPortrait
            
        Case prorBestFit
            Prn.Orientation = GetBestFit()
            
        End Select
        
        ' Get the width to height ratio of the picture
        dblRatio = m_picPicture.Width / m_picPicture.Height
        
        ' Get the area dimensions
        dblPrnWidth = Prn.ScaleX(Prn.ScaleWidth, Prn.ScaleMode, cintHighMetric)
        dblPrnHeight = Prn.ScaleY(Prn.ScaleHeight, Prn.ScaleMode, cintHighMetric)
        
        ' Get the width to height ratio for the printer
        dblPrnRatio = dblPrnWidth / dblPrnHeight
        
        ' Do the scaling to meet the printable area
        If dblRatio >= dblPrnRatio Then
            ' Calculate scale to full width
            dblPrnPicWidth = Prn.ScaleX(dblPrnWidth, cintHighMetric, Prn.ScaleMode)
            dblPrnPicHeight = Prn.ScaleY(dblPrnWidth / dblRatio, cintHighMetric, _
            Prn.ScaleMode)
        Else
            ' Calculate scale to full height
            dblPrnPicHeight = Prn.ScaleY(dblPrnHeight, cintHighMetric, Prn.ScaleMode)
            dblPrnPicWidth = Prn.ScaleX(dblPrnHeight * dblRatio, cintHighMetric, _
            Prn.ScaleMode)
        End If
        
        ' Call PaintPicture to do the printing
        Prn.PaintPicture m_picPicture, 0, 0, dblPrnPicWidth, dblPrnPicHeight
        
        ' Spool the print job
        Prn.EndDoc
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "PrintPicture"
        Resume PROC_EXIT
        
    End Sub
    
    
    
    Private Sub CaptureClient()
        ' Comments  : Captures the form's client area
        ' Parameters: None
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        Dim lngScaleX As Long
        Dim lngScaleY As Long
        
        On Error GoTo PROC_ERR
        
        ' Calculate the x and y values
        lngScaleX = m_frmPassed.ScaleX(m_frmPassed.ScaleWidth, _
        m_frmPassed.ScaleMode, vbPixels)
        
        lngScaleY = m_frmPassed.ScaleY(m_frmPassed.ScaleHeight, _
        m_frmPassed.ScaleMode, vbPixels)
        
        ' Capture the form's client area to a picture object
        Set m_picPicture = CaptureWindowToPicture(m_frmPassed.hwnd, True, 0, 0, _
        lngScaleX, lngScaleY)
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "CaptureClient"
        Resume PROC_EXIT
        
    End Sub
    
    Private Sub CaptureForm()
        ' Comments  : Captures the passed form
        ' Parameters: None
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        Dim lngScaleX As Long
        Dim lngScaleY As Long
        
        On Error GoTo PROC_ERR
        
        lngScaleX = m_frmPassed.ScaleX(m_frmPassed.Width, vbTwips, vbPixels)
        lngScaleY = m_frmPassed.ScaleY(m_frmPassed.Height, vbTwips, vbPixels)
        
        ' Capture the form's window to a picture object
        Set m_picPicture = CaptureWindowToPicture(m_frmPassed.hwnd, False, 0, 0, _
        lngScaleX, lngScaleY)
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "CaptureForm"
        Resume PROC_EXIT
        
    End Sub
    
    Public Function CaptureScreen()
        
        ' Comments  : Captures the entire screen
        ' Parameters: None
        ' Returns   : None
        ' Source    : Total VB SourceBook 6
        '
        Dim lnghWnd As Long
        Dim lngWidth As Long
        Dim lngHeight As Long
        
        On Error GoTo PROC_ERR
        
        ' Get the window handle of the desktop window
        
        'Private Declare Function SelectObject _
        Lib "GDI32" _
        (ByVal hdc As Long, _
        ByVal hObject As Long) _
        As Long
        
        'lnghWnd = SelectObject(me., Me.hwnd)
        lnghWnd = GetDesktopWindow()
        
        ' Calculate height and width
        lngWidth = Screen.Width \ Screen.TwipsPerPixelX
        lngHeight = Screen.Height \ Screen.TwipsPerPixelY
        
        Dim MedidaX As Double, MedidaY As Double
        
        If X1 > X2 Then
            MedidaX = X1 - X2
            X1 = X2
        Else
            MedidaX = X2 - X1
            
        End If
        
        If Y1 > Y2 Then
            MedidaY = Y1 - Y2
            Y1 = Y2
        Else
            MedidaY = Y2 - Y1
            
        End If
        
        ' Get the picture
        Set m_picPicture = CaptureWindowToPicture(lnghWnd, False, X1, Y1, MedidaX, MedidaY)
        
        'sPicture.Picture = m_picPicture
        
PROC_EXIT:
        Exit Function
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "CaptureScreen"
        Resume PROC_EXIT
        
    End Function
    
    Public Function CaptureWindowToPicture( _
        ByVal lnghWnd As Long, _
        ByVal fClientOnly As Boolean, _
        ByVal lngLeftPos As Long, _
        ByVal lngTopPos As Long, _
        ByVal lngWidth As Long, _
        ByVal lngHeight As Long) _
        As Picture
        ' Comments  : Captures the specified part of a window and returns the
        '             data as a picture object.
        ' Parameters: lnghWnd - Handle of the window to capture
        '             fClientOnly - True to capture the fClientOnly area,
        '             False to capture the entire window.
        '             lngLeftPos - left position in pixels of the window to capture
        '             lngTopPos - top position in pixels of the window to capture
        '             lngWidth - width in pixels of the window to capture
        '             lngHeight - height in pixels of the window to capture
        ' Returns   : OLE Picture object
        ' Source    : Total VB SourceBook 6
        '
        Dim lnghDCMem As Long
        Dim lnghBMP As Long
        Dim lnghBMPPrev As Long
        Dim lngRetval As Long
        Dim lnghdcSrc As Long
        Dim lnghPal As Long
        Dim lnghPalPrev As Long
        Dim lngRasterCapsScreen As Long
        Dim lngPaletteScreen As Long
        Dim lngPaletteSizeScreen As Long
        Dim LogPal As LOGPALETTE
        Const clngVGASize As Long = 256
        
        On Error GoTo PROC_ERR
        
        If fClientOnly Then
            ' Get the device context for the client area only
            lnghdcSrc = GetDC(lnghWnd)
        Else
            ' Get the device context for the entire window
            lnghdcSrc = GetWindowDC(lnghWnd)
        End If
        
        ' Get the properties of the screen to determine the palette and
        ' the size of the palette
        lngRasterCapsScreen = GetDeviceCaps(lnghdcSrc, RASTERCAPS)
        lngPaletteScreen = lngRasterCapsScreen And RC_PALETTE
        lngPaletteSizeScreen = GetDeviceCaps(lnghdcSrc, SIZEPALETTE)
        
        ' Make the device context for copying
        lnghDCMem = CreateCompatibleDC(lnghdcSrc)
        
        ' Make the bitmap and place it into the device context
        lnghBMP = CreateCompatibleBitmap(lnghdcSrc, lngWidth, lngHeight)
        lnghBMPPrev = SelectObject(lnghDCMem, lnghBMP)
        
        
        ' Does the screen have a palette?
        If lngPaletteScreen Then
            If (lngPaletteSizeScreen = clngVGASize) Then
                
                ' Make a copy of the system palette
                LogPal.palVersion = &H300
                LogPal.palNumEntries = clngVGASize
                
                ' Get the palette entries
                lngRetval = GetSystemPaletteEntries(lnghdcSrc, 0, clngVGASize, _
                LogPal.palPalEntry(0))
                
                ' Create the palette
                lnghPal = CreatePalette(LogPal)
                
                ' Finish up the palette
                lnghPalPrev = SelectPalette(lnghDCMem, lnghPal, 0)
                lngRetval = RealizePalette(lnghDCMem)
            End If
            
        End If
        
        ' Blit the screen image into the device context
        lngRetval = BitBlt(lnghDCMem, 0, 0, lngWidth, lngHeight, lnghdcSrc, _
        lngLeftPos, lngTopPos, vbSrcCopy)
        
        ' Remove the copy of the screen image
        lnghBMP = SelectObject(lnghDCMem, lnghBMPPrev)
        
        ' Restore the previous palette if we selected a new one
        If lngPaletteScreen Then
            If (lngPaletteSizeScreen = clngVGASize) Then
                lnghPal = SelectPalette(lnghDCMem, lnghPalPrev, 0)
            End If
        End If
        
        ' Release resources
        lngRetval = DeleteDC(lnghDCMem)
        lngRetval = ReleaseDC(lnghWnd, lnghdcSrc)
        
        ' Set the return picture
        Set CaptureWindowToPicture = CreatePictureFromBitmap(lnghBMP, lnghPal)
        
PROC_EXIT:
        Exit Function
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "CaptureWindowToPicture"
        Resume PROC_EXIT
        
    End Function
    
    Private Function CreatePictureFromBitmap( _
        ByVal lnghBMP As Long, _
        ByVal lnghPal As Long) _
        As Picture
        ' Comments  : Creates a bitmap object from the specified bitmap and palette
        ' Parameters: lnghBMP - handle to a bitmap
        '             lnghPal - handle to a palette. If the bitmap doesn't have a
        '             stored palette, use Null for this parameter.
        ' Returns   : VB Picture object containing the bitmap
        ' Source    : Total VB SourceBook 6
        '
        Dim lngRetval As Long
        Dim Pic As PictureBMP
        Dim IPic As IPicture
        Dim IID_IDispatch As GUID
        
        On Error GoTo PROC_ERR
        
        ' Populate the GUID structure with IDispatch interface id info
        With IID_IDispatch
            .Data1 = &H20400
            .Data4(0) = &HC0
            .Data4(7) = &H46
        End With
        
        ' Populate the Pic structure
        With Pic
            ' Size of the structure
            .Size = Len(Pic)
            ' Set type to bitmap
            .Type = vbPicTypeBitmap
            ' Set the handle to the bitmap
            .lnghBMP = lnghBMP
            ' Handle to the palette object
            .lnghPal = lnghPal
        End With
        
        ' Make the call to create the object
        lngRetval = OleCreatePictureIndirect(Pic, IID_IDispatch, 1, IPic)
        
        ' Return the created object
        Set CreatePictureFromBitmap = IPic
        
        Set FrmCopia.Imagen = IPic
        
PROC_EXIT:
        Exit Function
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "CreatePictureFromBitmap"
        Resume PROC_EXIT
        
    End Function
    
    Private Function GetBestFit() As EnumPrintOrientation
        ' Comments  : Determines the best print orientation for the picture
        ' Parameters: None
        ' Returns   : Portrait or landscape as defined by the EnumPrintOrientation
        '             enumerated type
        ' Source    : Total VB SourceBook 6
        '
        On Error GoTo PROC_ERR
        
        If m_picPicture.Height >= m_picPicture.Width Then
            GetBestFit = prorPortrait
        Else
            GetBestFit = prorLandscape
        End If
        
PROC_EXIT:
        Exit Function
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "GetBestFit"
        Resume PROC_EXIT
        
    End Function
    
    
    Private Sub CaptureActiveWindow(ByVal sHwnd As Long)
        ' Comments  : Captures the active window
        ' Parameters: None
        ' Returns   : Nothing
        ' Source    : Total VB SourceBook 6
        '
        Dim hWndActive As Long
        Dim lngRetval As Long
        Dim RectActiveWin As rect
        Dim lngWidth As Long
        Dim lngHeight As Long
        
        On Error GoTo PROC_ERR
        
        ' Get the active window
        '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''antes=  hWndActive = GetForegroundWindow()
        
        ' Grab the Rect of the active window
        lngRetval = GetWindowRect(sHwnd, RectActiveWin) 'antes= lngRetval = GetWindowRect(hWndActive, RectActiveWin)
        
        ' Calculate the size
        lngWidth = RectActiveWin.Right - RectActiveWin.Left
        lngHeight = RectActiveWin.Bottom - RectActiveWin.Top
        
        ' Get the active window into a picture object
        Set m_picPicture = CaptureWindowToPicture(sHwnd, False, 0, 0, _
        lngWidth, lngHeight)
        
PROC_EXIT:
        Exit Sub
        
PROC_ERR:
        MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
        "CaptureActiveWindow"
        Resume PROC_EXIT
        
    End Sub
