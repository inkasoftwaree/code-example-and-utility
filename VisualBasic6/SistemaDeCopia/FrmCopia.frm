VERSION 5.00
Begin VB.Form FrmCopia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "COPYJEOV"
   ClientHeight    =   2085
   ClientLeft      =   480
   ClientTop       =   780
   ClientWidth     =   1425
   ClipControls    =   0   'False
   Icon            =   "FrmCopia.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2085
   ScaleWidth      =   1425
   Begin VB.CommandButton Command2 
      Caption         =   "Guarda"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   10
      Picture         =   "FrmCopia.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   10
      Width           =   650
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   720
      Picture         =   "FrmCopia.frx":2994
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   10
      Width           =   650
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   450
      Top             =   3375
   End
   Begin VB.Label LblCursor 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   2175
      TabIndex        =   12
      Top             =   4125
      Width           =   1545
   End
   Begin VB.Image ImgTrozo 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1035
      Picture         =   "FrmCopia.frx":365E
      ToolTipText     =   "Seleccionar área"
      Top             =   1725
      Width           =   285
   End
   Begin VB.Image ImgAyuda 
      Height          =   345
      Left            =   1035
      Picture         =   "FrmCopia.frx":3B68
      Stretch         =   -1  'True
      ToolTipText     =   "Ayuda"
      Top             =   900
      Width           =   345
   End
   Begin VB.Image Picture1 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1035
      Picture         =   "FrmCopia.frx":4252
      ToolTipText     =   "Seleccionar ventana"
      Top             =   1350
      Width           =   285
   End
   Begin VB.Label lblclass 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblclass"
      Height          =   195
      Left            =   210
      TabIndex        =   10
      Top             =   5010
      Width           =   510
   End
   Begin VB.Label lblwininfo 
      AutoSize        =   -1  'True
      Caption         =   "Window Info"
      Height          =   195
      Left            =   90
      TabIndex        =   9
      Top             =   4410
      Width           =   900
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00C0C0C0&
      BorderWidth     =   2
      X1              =   1170
      X2              =   5250
      Y1              =   4530
      Y2              =   4530
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   1170
      X2              =   5250
      Y1              =   4530
      Y2              =   4530
   End
   Begin VB.Label lblWintxt 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblwindow text"
      Height          =   195
      Left            =   210
      TabIndex        =   8
      Top             =   5250
      Width           =   990
   End
   Begin VB.Label lblhwnd 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblHWND"
      Height          =   195
      Left            =   210
      TabIndex        =   7
      Top             =   4770
      Width           =   675
   End
   Begin VB.Label lblxy 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lbl x,Y"
      Height          =   195
      Left            =   210
      TabIndex        =   6
      Top             =   7170
      Width           =   420
   End
   Begin VB.Label lblparent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblparent"
      Height          =   195
      Left            =   210
      TabIndex        =   5
      Top             =   5970
      Width           =   600
   End
   Begin VB.Label lblparentclass 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblparentclass"
      Height          =   195
      Left            =   210
      TabIndex        =   4
      Top             =   6210
      Width           =   960
   End
   Begin VB.Label lblParentText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblparenttext"
      Height          =   195
      Left            =   210
      TabIndex        =   3
      Top             =   6450
      Width           =   855
   End
   Begin VB.Label lblpwininfo 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Parent Window Info"
      Height          =   195
      Left            =   90
      TabIndex        =   2
      Top             =   5610
      Width           =   1410
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00C0C0C0&
      BorderWidth     =   2
      X1              =   1770
      X2              =   5250
      Y1              =   5730
      Y2              =   5730
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00FFFFFF&
      X1              =   1770
      X2              =   5250
      Y1              =   5730
      Y2              =   5730
   End
   Begin VB.Label lblmouseinfo 
      AutoSize        =   -1  'True
      Caption         =   "Mouse Info"
      Height          =   195
      Left            =   90
      TabIndex        =   1
      Top             =   6810
      Width           =   795
   End
   Begin VB.Line Line5 
      BorderColor     =   &H00C0C0C0&
      BorderWidth     =   2
      X1              =   1050
      X2              =   5250
      Y1              =   6930
      Y2              =   6930
   End
   Begin VB.Line Line6 
      BorderColor     =   &H00FFFFFF&
      X1              =   1050
      X2              =   5250
      Y1              =   6930
      Y2              =   6930
   End
   Begin VB.Line Line7 
      BorderColor     =   &H00C0C0C0&
      BorderWidth     =   2
      X1              =   810
      X2              =   5250
      Y1              =   7650
      Y2              =   7650
   End
   Begin VB.Line Line8 
      BorderColor     =   &H00FFFFFF&
      X1              =   810
      X2              =   5250
      Y1              =   7650
      Y2              =   7650
   End
   Begin VB.Label lblcontrols 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Controls"
      Height          =   195
      Left            =   90
      TabIndex        =   0
      Top             =   7530
      Width           =   570
   End
   Begin VB.Image Imagen 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   1155
      Left            =   10
      Picture         =   "FrmCopia.frx":475C
      Stretch         =   -1  'True
      ToolTipText     =   "Click aqui para ver el dibujo completo"
      Top             =   900
      Width           =   950
   End
End
Attribute VB_Name = "FrmCopia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
Dim WithEvents sh As cSystemHook
Attribute sh.VB_VarHelpID = -1

Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Private Declare Function GetParent Lib "user32" (ByVal hwnd As Long) As Long



Private Declare Function GetForegroundWindow& Lib "user32" ()
Private Declare Function GetWindowThreadProcessId& Lib "user32" (ByVal hwnd As Long, lpdwProcessId As Long)
Private Declare Function GetKeyboardLayout& Lib "user32" (ByVal dwLayout As Long)
Private Declare Function MapVirtualKeyEx Lib "user32" Alias "MapVirtualKeyExA" (ByVal uCode As Long, ByVal uMapType As Long, ByVal dwhkl As Long) As Long


Private Const HWND_BOTTOM = 1
Private Const HWND_NOTOPMOST = -2
Private Const HWND_TOP = 0
Private Const HWND_TOPMOST = -1
Private Const SWP_NOMOVE = &H2
Private Const SWP_NOSIZE = &H1

Private Declare Function GetActiveWindow Lib "user32" () As Long


Private Declare Function SetWindowPos Lib "user32" _
(ByVal hwnd As Long, ByVal hWndInsertAfter As Long, _
ByVal x As Long, ByVal y As Long, ByVal cx As Long, _
ByVal cy As Long, ByVal wFlags As Long) As Long


Dim WT_TEXT As String
Dim WT_PTEXT As String
Dim WC_NAME As String
Dim WC_PNAME As String
Dim wndHWND As Long
Dim Generic As Long
Dim OldHwnd As Long


Dim VentanaX As Double, VentanaY As Double
Dim varX As Double, varY As Double
Dim Area As Boolean






Private Sub ImgTrozo_Click()
    Area = True
    
End Sub

Private Sub sh_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim s As String
    If Button = vbLeftButton Then s = "Left Button "
    If Button = vbRightButton Then s = "Right Button "
    If Button = vbMiddleButton Then s = "Middle Button "
    If Shift = vbShiftMask Then s = s & "+ Shift "
    If Shift = vbCtrlMask Then s = s & "+ Ctrl "
    If Shift = vbAltMask Then s = s & "+ Alt "
    LblCursor.Caption = "Mouse info" & vbCrLf & "X = " & x & "  Y= " & y & vbCrLf
    VentanaX = x
    VentanaY = y
    If s <> "" Then LblCursor.Caption = LblCursor.Caption & Chr(10) & Chr(13) & s & "pressed"
End Sub

Private Sub Command2_Click()
    If FrmFoto.Visible = True Then Unload FrmFoto
    Dim Caja As New CLsCajaComun, Guardo As Boolean, Ruta As String
    Ruta = "Nombre Archivo de Mapa de Bits"
    If Caja.VBGetSaveFileName(Ruta, , , "Mapa de Bits (*.BMP)|*.BMP", , , "Guardar Dibujo Como .....", "BMP") = True Then
        If Imagen <> 0 Then
            SavePicture Imagen, Ruta
        End If
    Else
    End If
End Sub

Private Sub Command3_Click()
    If FrmFoto.Visible = True Then Unload Form2
    PrintPictureToFitPage Printer, Imagen.Picture
    Printer.EndDoc
End Sub


Private Sub Form_Load()
    
'    If DateDiff("m", Now, "06/011/2005") <= 0 Then
'        MsgBox ("Si desea comprar el producto escriba a jabreguch@hotmail.com, <Costo 5 $>")
'        End
'    End If
    
    Area = False
    MakeWindowAlwaysTop Me.hwnd
    
    Set sh = New cSystemHook
    sh.SetHook
    
End Sub

Private Sub Imagen_Click()
    FrmFoto.Picture = Imagen.Picture
    FrmFoto.Show
End Sub

Private Sub ImgAyuda_Click()
    frmAcercaDe.Show
End Sub



Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    Screen.MousePointer = 99
    Screen.MouseIcon = Me.Picture1.Picture
    Picture1.Picture = Nothing
    Timer1.Enabled = True
    
End Sub

Private Sub Picture1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    Picture1.Picture = Screen.MouseIcon
    Screen.MousePointer = vbDefault
    Timer1.Enabled = False
    
    If FrmFoto.Visible = True Then Unload FrmFoto
    
    Dim P As New ClsCopia
    P.Clear
    P.CaptureType = ecstActive
    P.Capture (wndHWND)
    
    Set Imagen.Picture = P.PictureData
    
    Clipboard.Clear   ' Borra el Portapapeles.
    Clipboard.SetData P.PictureData
    
End Sub

Private Sub Timer1_Timer()
    
    '  Dim RectActiveWin As rect
    '
    ' wndHWND = GetForegroundWindow()
    '
    ' lngRetval = GetWindowRect(wndHWND, RectActiveWin)
    
    WC_NAME = Space$(255)
    WC_PNAME = Space$(255)
    WT_TEXT = Space$(255)
    WT_PTEXT = Space$(255)
    wndHWND = WindowFromPoint(VentanaX, VentanaY)
    
    lblhwnd.Caption = "Window Handle: Decimal = " & wndHWND & " , Hex = " & Hex(wndHWND)
    Generic = GetClassName(wndHWND, WC_NAME, 100)
    lblclass.Caption = "Window Class Name: " & Trim$(WC_NAME)
    lblparent.Caption = "Window Parent: Decimal = " & GetParent(wndHWND) & " , HEX = " & Hex(GetParent(wndHWND))
    Generic = GetClassName(GetParent(wndHWND), WC_PNAME, 100)
    lblparentclass.Caption = "Parent Class Name: " & Trim$(WC_PNAME)
    Generic = GetWindowText(wndHWND, WT_TEXT, 255)
    lblWintxt.Caption = "Window Text: " & Trim$(WT_TEXT)
    Me.Caption = "Window Text: " & Trim$(WT_TEXT)
    Generic = GetWindowText(GetParent(wndHWND), WT_PTEXT, 255)
    lblParentText.Caption = "Parent Window Text: " & Trim$(WT_PTEXT)
    
    
End Sub
Public Sub PrintPictureToFitPage(Prn As Printer, Pic As Picture)
    Const vbHiMetric As Integer = 8
    Dim PicRatio As Double
    Dim PrnWidth As Double
    Dim PrnHeight As Double
    Dim PrnRatio As Double
    Dim PrnPicWidth As Double
    Dim PrnPicHeight As Double
    ' Determine if picture should be printed in landscape or portrait
    ' and set the orientation
    If Pic.Height >= Pic.Width Then
        Prn.Orientation = vbPRORPortrait ' Taller than wide
    Else
        Prn.Orientation = vbPRORLandscape         ' Wider than tall
    End If
    ' Calculate device independent Width to Height ratio for picture
    PicRatio = Pic.Width / Pic.Height
    ' Calculate the dimentions of the printable area in HiMetric
    PrnWidth = Prn.ScaleX(Prn.ScaleWidth, Prn.ScaleMode, vbHiMetric)
    PrnHeight = Prn.ScaleY(Prn.ScaleHeight, Prn.ScaleMode, vbHiMetric)
    ' Calculate device independent Width to Height ratio for printer
    PrnRatio = PrnWidth / PrnHeight
    ' Scale the output to the printable area
    If PicRatio >= PrnRatio Then
        ' Scale picture to fit full width of printable area
        PrnPicWidth = Prn.ScaleX(PrnWidth, vbHiMetric, Prn.ScaleMode)
        PrnPicHeight = Prn.ScaleY(PrnWidth / PicRatio, vbHiMetric, Prn.ScaleMode)
    Else
        ' Scale picture to fit full height of printable area
        PrnPicHeight = Prn.ScaleY(PrnHeight, vbHiMetric, Prn.ScaleMode)
        PrnPicWidth = Prn.ScaleX(PrnHeight * PicRatio, vbHiMetric, Prn.ScaleMode)
    End If
    ' Print the picture using the PaintPicture method
    Prn.PaintPicture Pic, 0, 0, PrnPicWidth, PrnPicHeight
End Sub



Private Sub sh_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim s As String
    s = "KeyCode " & KeyCode
    s = s + CharFromKeyCode(KeyCode)
    If Shift = vbShiftMask Then s = s & " + Shift "
    If Shift = vbCtrlMask Then s = s & " + Ctrl "
    If Shift = vbAltMask Then s = s & " + Alt "
    'Text2 = Text2 & vbCrLf & s & " down"
    ' Uncomment following string and all your input will be replaced with "a"
    '   KeyCode = vbKeyA
End Sub

Private Sub sh_KeyUp(KeyCode As Integer, Shift As Integer)
    Dim s As String
    s = "KeyCode " & KeyCode
    s = s + CharFromKeyCode(KeyCode)
    If Shift = vbShiftMask Then s = s & " + Shift "
    If Shift = vbCtrlMask Then s = s & " + Ctrl "
    If Shift = vbAltMask Then s = s & " + Alt "
    'Text2 = Text2 & vbCrLf & s & " up"
End Sub

Private Sub sh_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim s As String
    If Button = vbLeftButton Then s = "Left Button "
    If Button = vbRightButton Then s = "Right Button "
    If Button = vbMiddleButton Then s = "Middle Button "
    If Shift = vbShiftMask Then s = s & "+ Shift "
    If Shift = vbCtrlMask Then s = s & "+ Ctrl "
    If Shift = vbAltMask Then s = s & "+ Alt "
    varX = x
    varY = y
    'Text1 = Text1 & vbCrLf & s & "Down at pos (pixels): " & CStr(X) & " , " & CStr(Y)
End Sub

Private Sub sh_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim s As String
    If Button = vbLeftButton Then s = "Left Button "
    If Button = vbRightButton Then s = "Right Button "
    If Button = vbMiddleButton Then s = "Middle Button "
    If Shift = vbShiftMask Then s = s & "+ Shift "
    If Shift = vbCtrlMask Then s = s & "+ Ctrl "
    If Shift = vbAltMask Then s = s & "+ Alt "
    
    ' Text1 = Text1 & vbCrLf & s & "Up at pos (pixels): " & CStr(X) & " , " & CStr(Y)
    If Area = True Then
        Dim P As New ClsCopia
        Clipboard.Clear   ' Borra el Portapapeles.
        
        P.Clear
        P.CaptureType = ecstScreen
        P.X1 = varX
        P.Y1 = varY
        P.X2 = x
        P.Y2 = y
        
        'Set Imagen.Picture = P.CaptureWindowToPicture(Me.hwnd, False, varX1, varY1, varX2, varY2)
        'Set Imagen.Picture = P.CaptureWindowToPicture(Me.hwnd, False, varX1 / Screen.TwipsPerPixelX, varY1 / Screen.TwipsPerPixelY, varX2 / Screen.TwipsPerPixelX, varY2 / Screen.TwipsPerPixelY)
        
        P.Capture (wndHWND)
        Set Imagen.Picture = P.PictureData
        Clipboard.SetData P.PictureData
        
        Area = False
        
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    sh.RemoveHook
    Set sh = Nothing
    End
    Set FrmCopia = Nothing
    Set FrmFoto = Nothing
End Sub

Private Function CharFromKeyCode(k As Integer) As String
    Dim s As String
    Select Case k
    Case vbKeyBack:     s = "BackSpace"
    Case vbKeyTab:      s = "Tab"
    Case vbKeyClear:    s = "Clear"
    Case vbKeyReturn:   s = "Enter"
    Case vbKeyShift:    s = "Shift"
    Case vbKeyControl:  s = "Ctrl"
    Case vbKeyMenu:     s = "Alt"
    Case vbKeyPause:    s = "Pause"
    Case vbKeyCapital:  s = "CapsLock"
    Case vbKeyEscape:   s = "ESC"
    Case vbKeySpace:    s = "SPACEBAR"
    Case vbKeyPageUp:   s = "PAGE UP"
    Case vbKeyPageDown: s = "PAGE DOWN"
    Case vbKeyEnd:      s = "END"
    Case vbKeyHome:     s = "HOME"
    Case vbKeyLeft:     s = "LEFT ARROW"
    Case vbKeyUp:       s = "UP ARROW"
    Case vbKeyRight:    s = "RIGHT ARROW"
    Case vbKeyDown:     s = "DOWN ARROW"
    Case vbKeySelect:   s = "SELECT"
    Case vbKeyPrint:    s = "PRINT SCREEN"
    Case vbKeyExecute:  s = "EXECUTE"
    Case vbKeySnapshot: s = "SNAPSHOT"
    Case vbKeyInsert:   s = "INS"
    Case vbKeyDelete:   s = "DEL"
    Case vbKeyHelp:     s = "HELP"
    Case vbKeyNumlock:  s = "NUM LOCK"
    Case vbKey0 To vbKey9: s = Chr$(k)
    Case vbKeyA To vbKeyZ: s = Chr$(MapVirtualKeyEx(k, 2, GetKeyboardLayout(GetWindowThreadProcessId(GetForegroundWindow, 0))))
    Case vbKeyF1 To vbKeyF16: s = "F" & CStr(k - 111)
    Case vbKeyNumpad0 To vbKeyNumpad9: s = "Numpad " & CStr(k - 95)
    Case vbKeyMultiply: s = "Numpad {*}"
    Case vbKeyAdd: s = "Numpad {+}"
    Case vbKeySeparator: s = "Numpad {ENTER}"
    Case vbKeySubtract: s = "Numpad {-}"
    Case vbKeyDecimal: s = "Numpad {.}"
    Case vbKeyDivide: s = "Numpad {/}"
    Case Else
        s = Chr$(MapVirtualKeyEx(k, 2, GetKeyboardLayout(GetWindowThreadProcessId(GetForegroundWindow, 0))))
    End Select
    CharFromKeyCode = "[" & s & " key]"
End Function

Private Sub sh_SystemKeyDown(KeyCode As Integer)
    Dim s As String
    s = "SystemKey " & KeyCode
    s = s + CharFromKeyCode(KeyCode)
    'Text2 = Text2 & vbCrLf & s & " down"
    If KeyCode = vbKeyF4 Then KeyCode = 0
End Sub
'Pass the form's hwnd.  The first routine ensures the form will
'always be on top.  The second reverts back to the normal state

Private Sub MakeWindowAlwaysTop(hwnd As Long)
    
    SetWindowPos hwnd, HWND_TOPMOST, 0, 0, 0, 0, _
    SWP_NOMOVE + SWP_NOSIZE
    
End Sub

