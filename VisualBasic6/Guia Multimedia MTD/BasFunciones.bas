Attribute VB_Name = "BasFunciones"
Option Explicit
Public Const ProgTitle = "FX Demo"

'API Decalaration for FlashWindow
Declare Function FlashWindow Lib "user32" (ByVal hwnd As Long, _
   ByVal bInvert As Long) As Long
   
'Declarations for ExplodeForm
Type RECT
        Left As Long
        Top As Long
        Right As Long
        Bottom As Long
End Type
Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, _
   lpRect As RECT) As Long
Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, _
   ByVal hdc As Long) As Long
Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, _
   ByVal hObject As Long) As Long  'note error in declare
Declare Function Rectangle Lib "gdi32" (ByVal hdc As Long, _
   ByVal X1 As Long, ByVal Y1 As Long, _
   ByVal X2 As Long, ByVal Y2 As Long) As Long
Sub Degradado(frm As Form, TheColor As Integer)
    Dim DS, DW, SM, SH
    Dim I As Integer
    Const Inside_Solid = 6
    Const Copy_Pen = 13
    
    DS = frm.DrawStyle                  'save 'em
    DW = frm.DrawWidth
    SM = frm.ScaleMode
    SH = frm.ScaleHeight
    frm.DrawStyle = vbInsideSolid
    frm.DrawWidth = 2
    frm.ScaleMode = vbPixels
    frm.ScaleHeight = 256
    For I = 0 To 255
         Select Case TheColor
            Case 0
               frm.Line (0, I)-(frm.Width, I + 1), _
                  RGB(255 - I, 0, 0), B 'red
            Case 1
               frm.Line (0, I)-(frm.Width, I + 1), _
                  RGB(0, 255 - I, 0), B 'green
            Case 2
               frm.Line (0, I)-(frm.Width, I + 1), _
                  RGB(0, 0, 255 - I), B 'blue
            Case Else
            
               'MsgBox "Internal Error in Color Selection!"
                   frm.Line (0, I)-(frm.Width, I + 1), _
                  RGB(255 - I, 255 - I, 255), B 'blue
         End Select
    Next I
    frm.DrawStyle = DS          'restore the settings
    frm.DrawWidth = DW
    frm.ScaleHeight = SH        'must be restored before ScaleMode
    frm.ScaleMode = SM
End Sub

Sub ExplodeForm(frm As Form, Steps As Long, Color As Long)
   Dim ThisRect As RECT, RectWidth As Integer, RectHeight As Integer, _
      ScreenDevice As Long, NewBrush As Long, OldBrush As Long, _
      I As Long, X As Integer, Y As Integer, XRect As Integer, YRect As Integer
   If Steps < 20 Then Steps = 20
   'Zooming speed will be different based on machine speed!
   If Color = 0 Then
      Color = frm.BackColor
   End If
   Steps = Steps * 10
   'Get current form window dimensions
   GetWindowRect frm.hwnd, ThisRect
   RectWidth = (ThisRect.Right - ThisRect.Left)
   RectHeight = ThisRect.Bottom - ThisRect.Top
   'Get a device handle for the screen
   ScreenDevice = GetDC(0)
   'Create a brush for drawing to the screen
   'and save the old brush
   NewBrush = CreateSolidBrush(Color)
   OldBrush = SelectObject(ScreenDevice, NewBrush)
   For I = 1 To Steps
      XRect = RectWidth * (I / Steps)
      YRect = RectHeight * (I / Steps)
      X = ThisRect.Left + (RectWidth - XRect) / 2
      Y = ThisRect.Top + (RectHeight - YRect) / 2
      'Incrementally draw rectangle
      Rectangle ScreenDevice, X, Y, X + XRect, Y + YRect
   Next I
   'Return old brush and delete screen device context handle
   'Then destroy brush that drew rectangles
   Call SelectObject(ScreenDevice, OldBrush)
   Call ReleaseDC(0, ScreenDevice)
   DeleteObject (NewBrush)
End Sub

Public Sub CenterForm(frm As Form)
    frm.Move (Screen.Width - frm.Width) \ 2, _
        (Screen.Height - frm.Height) \ 2
End Sub

