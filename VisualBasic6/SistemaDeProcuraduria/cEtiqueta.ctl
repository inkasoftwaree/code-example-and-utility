VERSION 5.00
Begin VB.UserControl cEtiqueta 
   ClientHeight    =   525
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2550
   ScaleHeight     =   525
   ScaleWidth      =   2550
   Begin VB.Line LArriba 
      DrawMode        =   12  'Nop
      X1              =   0
      X2              =   3000
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line LAbajo 
      X1              =   0
      X2              =   4095
      Y1              =   765
      Y2              =   765
   End
   Begin VB.Line LDerecha 
      X1              =   3960
      X2              =   3960
      Y1              =   0
      Y2              =   720
   End
   Begin VB.Line LIzquierda 
      DrawMode        =   12  'Nop
      X1              =   0
      X2              =   0
      Y1              =   0
      Y2              =   720
   End
End
Attribute VB_Name = "cEtiqueta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const LF_FACESIZE = 32
Private Type LOGFONT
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
    lfFaceName(1 To LF_FACESIZE) As Byte
End Type
Private Const OBJ_FONT = 6
Private Declare Function TextOut Lib "gdi32" Alias "TextOutA" (ByVal hdc As Long, ByVal x As Long, ByVal Y As Long, ByVal lpString As String, ByVal nCount As Long) As Long
Private Declare Function CreateFontIndirect Lib "gdi32" Alias "CreateFontIndirectA" (lpLogFont As LOGFONT) As Long
Private Declare Function GetObject Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, lpObject As Any) As Long
Private Declare Function GetCurrentObject Lib "gdi32" (ByVal hdc As Long, ByVal uObjectType As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private strTitulo As String
Private intAngulo As Integer

Public Property Let Titulo(strValor As String)
    strTitulo = strValor
End Property
Public Property Get Titulo() As String
    Titulo = strTitulo
End Property
Private Function GetFont(hdc As Long, Angle As Double) As Long
    Dim hFont           As Long
    Dim lf              As LOGFONT
    hFont = GetCurrentObject(hdc, OBJ_FONT)
    'Retrieve the LOGFONT structure from the font handle.
    GetObject hFont, Len(lf), lf
    'Change the font angle
    lf.lfEscapement = CInt(Angle * 10)
    lf.lfOrientation = lf.lfEscapement
    'Create a new font
    GetFont = CreateFontIndirect(lf)
End Function
Private Sub DrawText(hdc As Long, Text As String, x As Integer, Y As Integer, _
    Angle As Double, Color As Long)
    Dim hFont           As Long
    Dim hPrevFont       As Long
    
    SetTextColor hdc, Color
    'Create a font for the rotated text
    hFont = GetFont(hdc, Angle)
    'Select the font into the DC
    hPrevFont = SelectObject(hdc, hFont)
    'Draw the text
    TextOut hdc, x, Y, Text, Len(Text)
    'Select back the previous font
    SelectObject hdc, hPrevFont
    'destroy the font object.
    DeleteObject hFont
End Sub
Private Sub Texto()
    Dim x               As Integer
    Dim Y               As Integer
    Dim Angle As Double
    UserControl.ScaleMode = vbPoints
    If intAngulo = 0 Then
        Y = (UserControl.ScaleHeight / 2) - (UserControl.Font.Size / 2)
        x = 10
    ElseIf intAngulo = 90 Then
        Dim sglAltoTamanoTexto As Single, sglAnchoTamanoTexto As Single
        sglAltoTamanoTexto = TextWidth(strTitulo)
        Y = UserControl.CurrentY
        x = (UserControl.ScaleWidth / 2) - (UserControl.Font.Size / 2)
    End If
    
    
    'X = 10: Y = 5
    'You can change the Angle value from 0 and up to 360 degrees in steps of 0.1 degrees.
    
    Angle = intAngulo
    
    'Draw the text in 3 colors in order to create 3D effect.
    
    DrawText hdc, strTitulo, x - 1, Y - 1, Angle, RGB(0, 0, 0)
    DrawText hdc, strTitulo, x, Y, Angle, RGB(255, 255, 255)
    
End Sub

Private Sub UserControl_Paint()
    Gradient 80, 60, 255, True
    Texto
End Sub

Sub Gradient(Redval&, Greenval&, Blueval&, TopToBottom As Boolean)
    'TheObject can be any object that supports the Line method (like forms and pictures).
    'Redval, Greenval, and Blueval are the Red, Green, and Blue starting values from 0 to 255.
    'TopToBottom determines whether the gradient will draw down or up.
    UserControl.ScaleMode = vbTwips
    Dim Step%, Reps%, FillTop%, FillLeft%, FillRight%, FillBottom%, HColor$
    'This will create 63 steps in the gradient. This looks smooth on 16-bit and 24-bit color.
    'You can change this, but be careful. You can do some strange-looking stuff with it...
    If intAngulo = 0 Then
        Step = (UserControl.Width / 63)
    ElseIf intAngulo = 90 Then
        Step = (UserControl.Height / 63)
    End If
    'This tells it whether to start on the top or the bottom and adjusts variables accordingly.
    If intAngulo = 0 Then
        If TopToBottom = True Then FillTop = 0 Else FillTop = UserControl.Width - Step
    ElseIf intAngulo = 90 Then
        If TopToBottom = True Then FillTop = 0 Else FillTop = UserControl.Height - Step
    End If
    FillLeft = 0
    If intAngulo = 0 Then
        FillRight = UserControl.Width
    ElseIf intAngulo = 90 Then
        FillRight = UserControl.Height
    End If
    FillBottom = FillTop + Step
    'If you changed the number of steps, change the number of reps to match it.
    'If you don't, the gradient will look all funny.
    For Reps = 1 To 63
        'This draws the colored bar.
        If intAngulo = 0 Then
            UserControl.Line (FillTop, FillLeft)-(FillBottom, FillRight), RGB(Redval, Greenval, Blueval), BF
        ElseIf intAngulo = 90 Then
            UserControl.Line (FillLeft, FillTop)-(FillRight, FillBottom), RGB(Redval, Greenval, Blueval), BF
        End If
        'This decreases the RGB values to darken the color.
        'Lower the value for "squished" gradients. Raise it for incomplete gradients.
        'Also, if you change the number of steps, you will need to change this number.
        Redval = Redval - 4
        Greenval = Greenval - 4
        Blueval = Blueval - 4
        'This prevents the RGB values from becoming negative, which causes a runtime error.
        If Redval <= 0 Then Redval = 0
        If Greenval <= 0 Then Greenval = 0
        If Blueval <= 0 Then Blueval = 0
        'More top or bottom stuff; Moves to next bar.
        
        If TopToBottom = True Then FillTop = FillBottom Else FillTop = FillTop - Step
        
        FillBottom = FillTop + Step
    Next
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    strTitulo = PropBag.ReadProperty("Titulo", "")
    intAngulo = PropBag.ReadProperty("Angulo", 0)
    Set UserControl.Font = PropBag.ReadProperty("Fuente", UserControl.Font)
End Sub

Private Sub UserControl_Resize()
    LArriba.X1 = 0
    LArriba.X2 = UserControl.Width
    LArriba.Y1 = 0
    LArriba.Y2 = 0
    LArriba.ZOrder 1
    
    
    LAbajo.X1 = 0
    LAbajo.X2 = UserControl.Width
    LAbajo.Y1 = UserControl.Height - 10
    LAbajo.Y2 = UserControl.Height - 10
    
    
    LIzquierda.X1 = 0
    LIzquierda.X2 = 0
    LIzquierda.Y1 = 0
    LIzquierda.Y2 = UserControl.Height
    
    
    LDerecha.X1 = UserControl.Width - 10
    LDerecha.X2 = UserControl.Width - 10
    LDerecha.Y1 = 0
    LDerecha.Y2 = UserControl.Height
    
End Sub


Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Call PropBag.WriteProperty("Titulo", strTitulo, "")
    Call PropBag.WriteProperty("Fuente", UserControl.Font, Ambient.Font)
    Call PropBag.WriteProperty("Angulo", intAngulo, 0)
End Sub

Public Property Get Fuente() As Font
    Set Fuente = UserControl.Font
End Property

Public Property Set Fuente(ByVal vNewValue As Font)
    
    Set UserControl.Font = vNewValue
    PropertyChanged "Font"
    
End Property

Public Property Get Angulo() As Integer
    Angulo = intAngulo
End Property

Public Property Let Angulo(ByVal vNewValue As Integer)
    intAngulo = vNewValue
End Property

