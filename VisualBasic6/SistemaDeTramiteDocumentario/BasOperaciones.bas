Attribute VB_Name = "BasOperaciones"
Option Explicit
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Public Const LB_SETTABSTOPS = &H192
''''''''''''''''''''''''''''''''''''''''''''''''
Public Declare Function ShellAbout Lib "SHELL32.DLL" Alias "ShellAboutA" (ByVal hwnd As Long, ByVal szApp As String, ByVal szOtherStuff As String, ByVal hIcon As Long) As Long 'DEL FORMULARIO aCERCA DE
Public Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

'DESPLIEGA UN COMBO BOX

Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpbuffer As String, nSize As Long) As Long
' para averiguar el usuario actual de Windows

'Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long

'#If Win32 Then
    'Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
        (ByVal hwnd As Long, ByVal wMsg As Long, _
         ByVal wParam As Long, lParam As Any) As Long
'#Else
    'Declare Function SendMessage Lib "User" _
        (ByVal hwnd As Integer, ByVal wMsg As Integer, _
         ByVal wParam As Integer, lParam As Any) As Long
'#End If

'Declaracion de Registros
Type Dato1
     ENTIDAD As String 'VARIABLES DE LA EMPRE
     AREA As String
     Direccion As String 'VARIABLES DE LA EMPRESA
     EMAIL As String 'VARIABLES DE LA EMPRESA
     Web As String 'VARIABLES DE LA EMPRESA
  
     EDITAR As Integer
     ELIMINA As Integer
     ADMINSITRADOR As Integer
     BUSCATODO As Integer
     ENVIAVARIOS As Integer
     VERTODO As Integer
          
     TIPOUSUARIO As String
     IDUSUARIO As Double
     NOMBREUSUARIO As String
     IDAREA As Double
     Usuario As String
     
     IDESTADODEFAULT As Byte
     ESTADODEFAULT As String
     IDTIPOEXPEDIENTE As Byte
     TIPOEXPEDIENTE  As String
     IDAREADEFAULT As Byte
     AREADEFAULT As String
     Vista As Byte
End Type
Public Glo As Dato1

Type Dato2
     Pin As Boolean
     ID As Double
     IDD As Double
     Criterio As String
     NOMBRE As String
End Type
Public TConsulta As Dato2

Type Dato3
     Pin As Boolean
     CRITERIOEXPEDIENTE As String
     CRITERIOESCRITO As String
End Type
Public TCriterio As Dato3

Type Dato4
     ENVIO As Boolean
     GRABA As Integer
End Type
Public TEvento As Dato4


Public Enum ETabla
    TipoMateria
    TipoArea
End Enum

'Otras Variables Publicas
Public sObjeto As Object
Public sSql As String
Public GRABAR As Integer, i As Integer, Marca As Variant, Campo As String, Criterio As String, Buscar As String
Public Resp As String 'VARIABLE DEL COMBO BOX DESPLEGABLE
Public Combo1Borrado As Boolean 'procedim0iento del combo



Public Sub SeleccionarTexto()
Dim oMyTextBox As Object
Set oMyTextBox = Screen.ActiveControl
    If TypeName(oMyTextBox) = "TextBox" Then
        i = Len(oMyTextBox.Text)
        oMyTextBox.SelStart = 0
        oMyTextBox.SelLength = i
    End If
End Sub
Public Function SQLParams(Texto As String, ParamArray Params() As Variant) As String
  Dim ptr As Long
  Dim rtn As String
  Dim Param As Variant
  rtn = Texto
  ptr = 1
  For Each Param In Params()
      ptr = InStr(ptr, rtn, "?")
      If ptr Then
         rtn = Left$(rtn, ptr - 1) & Param & Mid$(rtn, 1 + ptr)
      End If
  Next
  SQLParams = rtn
End Function
Public Sub unCombo_KeyDown(KeyCode As Integer)
    If KeyCode = vbKeyDelete Then
        Combo1Borrado = True
    Else
        Combo1Borrado = False
    End If
End Sub
Public Sub unCombo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyBack Then
     Combo1Borrado = True
    Else
     Combo1Borrado = False
  End If
End Sub
Public Sub unCombo_Change(ByVal sText As String, elCombo As ComboBox, Optional sCero As Boolean = False)
  
  Dim i As Integer, L As Integer, Encontro As Boolean
  Static sIndex As Byte, sL As Integer
  If sCero = True Then
     If Trim(elCombo.Text) = "" Then
        elCombo.ListIndex = -1
     End If
     If Not Combo1Borrado Then
       L = Len(sText)
      With elCombo
          For i = 0 To .ListCount - 1
              If StrComp(sText, Left$(.List(i), L), 1) = 0 Then
                 .ListIndex = i
                 '.Text = .List(.ListIndex)
                 .SelStart = L
                 .SelLength = Len(.Text) - .SelStart
                 'sIndex = .ListIndex
                 'sL = L
                 'Encontro = True
                 Exit For
              End If
          Next
     End With
     End If
     
     sIndex = 0
     Exit Sub
  End If
  
  Encontro = False
  If Not Combo1Borrado Then
     L = Len(sText)
     With elCombo
          For i = 0 To .ListCount - 1
              If StrComp(sText, Left$(.List(i), L), 1) = 0 Then
                 .ListIndex = i
                 .Text = .List(.ListIndex)
                 .SelStart = L
                 
                 .SelLength = Len(.Text) - .SelStart
                 
                 sIndex = .ListIndex
                 sL = L
                 Encontro = True
                 Exit For
              End If
          Next
          If Encontro = False Then
             .ListIndex = sIndex
             .SelStart = sL
             .SelLength = Len(.Text) - .SelStart
          End If
     End With
  End If
End Sub
Public Sub Espera(Segundos As Single)
  Dim ComienzoSeg As Single
  Dim FinSeg As Single
  ComienzoSeg = Timer
  FinSeg = ComienzoSeg + Segundos
  Do While FinSeg > Timer
     DoEvents
     If ComienzoSeg > Timer Then
        FinSeg = FinSeg - 24 * 60 * 60
     End If
  Loop
End Sub
Public Sub PObj(sForm As Form, Optional sBlanqueo As Boolean = False, _
Optional sActivo As Boolean = False, Optional sTagDato As String)

    Dim sColor As String, MiControl As Control
    If sActivo = True Then
       sColor = &H40&
     ElseIf sActivo = False Then
       sColor = &H0&
    End If
   
    If Trim(sTagDato) = "" Then sTagDato = "nanciquebertha"

    For Each MiControl In sForm.Controls
        If Trim(MiControl.Tag) = "Dato" Or Trim(MiControl.Tag) = sTagDato Then
           If TypeName(MiControl) = "ComboBox" Then
              If sBlanqueo = True Then
                 MiControl.ListIndex = -1
              End If
              MiControl.BackColor = sColor
              MiControl.Locked = sActivo
             ElseIf TypeName(MiControl) = "TextBox" Then
              If sBlanqueo = True Then
                  MiControl.Text = ""
              End If
              MiControl.BackColor = sColor
              MiControl.Locked = Not sActivo
             ElseIf TypeName(MiControl) = "Label" Then
              If sBlanqueo = True Then
                  MiControl.Caption = ""
              End If
              MiControl.BackColor = sColor
             ElseIf TypeName(MiControl) = "OptionButton" Then
              If sBlanqueo = True Then
                  MiControl.Value = False
              End If
              MiControl.Enabled = sActivo
             ElseIf TypeName(MiControl) = "CheckBox" Then
              If sBlanqueo = True Then
                 MiControl.Value = 0
              End If
              MiControl.Enabled = sActivo
             ElseIf TypeName(MiControl) = "Image" Or TypeName(MiControl) = "PictureBox" Then
              If sBlanqueo = True Then
                 MiControl.Picture = Nothing
              End If
             Else
              MiControl.Enabled = sActivo
           End If
        End If
    Next
End Sub


Public Sub PGrid(sForm As Object, sCol As Integer, sWidth As Integer, Optional sCap As String)

  With sForm.DataGrid1
       If sCol = -1 Then
          For i = 0 To sWidth
              .Columns(i).Width = 0
          Next i
          Exit Sub
       End If
       .Columns(sCol).Caption = sCap
       .Columns(sCol).Width = sWidth
  End With

End Sub

'Funcion para ingresar solo numeros
Public Function FNum(ByVal sAscii As Byte, Optional sMinimo As Double = -1, _
       Optional sMaximo As Double = -1) As Byte
    Dim OTexto As Object, sValor As Double
    Set OTexto = Screen.ActiveControl
 
    If TypeName(OTexto) = "TextBox" Then
        If sAscii = 8 Then
        
          ElseIf (Len(Trim(OTexto)) > 1 And sAscii = 45) Or sAscii = 47 Or sAscii = 46 Then
           sAscii = 0
         ElseIf (sAscii < 44 Or sAscii > 57) Then
           sAscii = 0
        End If
        FNum = sAscii
        

        If (Trim(OTexto.Text) <> "" And Trim(OTexto.Text) <> "-" And sAscii <> 0 And sAscii <> 8) Then
           sValor = Trim(OTexto.Text) & Chr(sAscii)
           
           If sMinimo <> 1 And sValor < sMinimo Then
                FNum = 0
               MsgBox ("El valor minimo a ingresar es " & sMinimo)
           End If
           
           If sMaximo <> -1 And sValor > sMaximo Then
              FNum = 0
              MsgBox ("El valor maximo a ingresar es " & sMaximo)
           End If
         End If
    End If
    
  ' Por ejemplo poner en el Evento KEYPREES del Tetx Box:
  'KeyAscii = FNum(KeyAscii)
  'le puedes poner la cantidad maxima y la mimina
End Function
Public Function PCaracter(sValor As String) As String
    sValor = Trim(sValor)
    sValor = Replace(sValor, "'", "´", , -1)
    sValor = Replace(sValor, "?", "¿", , -1)
    PCaracter = sValor
End Function

Public Function UsuarioActual() As String
    Dim sBuffer As String
    Dim lSize As Long
    Dim sUsuario As String
    
    sBuffer = Space$(260)
    lSize = Len(sBuffer)
    Call GetUserName(sBuffer, lSize)
    If lSize > 0 Then
        sUsuario = Left$(sBuffer, lSize)
        'Quitarle el CHR$(0) del final...
        lSize = InStr(sUsuario, Chr$(0))
        If lSize Then
            sUsuario = Left$(sUsuario, lSize - 1)
        End If
    Else
        sUsuario = ""
    End If
    UsuarioActual = sUsuario
    
     Dim loR As New Recordset
  Dim lnNumero, lnFichero
  Dim fl As Long, i As Long
  Dim Fragment As Long
  Dim Chunks
  Dim varChunk() As Byte
  
End Function

Public Sub PConsulta(N As Long, sConsulta As String)
  If N = 0 Then
    If RsC.State = adStateOpen Then RsC.Close
    RsC.Source = sConsulta
    RsC.Open
   ElseIf N = 1 Then
    If Rs1.State = adStateOpen Then Rs1.Close
    Rs1.Source = sConsulta
    Rs1.Open
   ElseIf N = 2 Then
    If Rs2.State = adStateOpen Then Rs2.Close
    Rs2.Source = sConsulta
    Rs2.Open
   ElseIf N = 100 Then
    If RShape.State = adStateOpen Then RShape.Close
    RShape.Source = sConsulta
    RShape.Open
  End If
End Sub

Public Sub PEjecuta(sConsulta As String)
  On Error Resume Next
    cmd.CommandText = sConsulta
    cmd.Execute
  On Error GoTo 0
End Sub

Public Sub PDibujaTexto(Frm As Form, sTexto As String, x As Integer, y As Integer)

Dim OldEscala As Integer, OldColorFuente As Long
OldEscala = Frm.ScaleMode
OldColorFuente = Frm.ForeColor
If Frm.ScaleMode <> vbTwips Then Frm.ScaleMode = vbTwips
Frm.ZOrder 0
Frm.ForeColor = RGB(32, 32, 32)
Frm.Font.name = "Arial"
Frm.Font.Size = 20
Frm.CurrentX = x
Frm.CurrentY = y
Frm.Print sTexto
Frm.ForeColor = RGB(255, 255, 255)
Frm.CurrentX = x - 35
Frm.CurrentY = y - 45
Frm.Print sTexto
Frm.ForeColor = vbYellow
Frm.CurrentX = x - 25
Frm.CurrentY = y - 35
Frm.Print sTexto
Frm.ScaleMode = OldEscala
Frm.ForeColor = OldColorFuente



End Sub

Public Sub PDibujaBorde(Frm As Form, NLinea As Integer, sColor As Long)

Dim i As Integer, Restaura As Boolean, OldEscala As Integer
Const DrawAncho = 2

OldEscala = Frm.ScaleMode

Frm.ScaleMode = vbPixels

Restaura = Frm.AutoRedraw

Frm.AutoRedraw = True
Frm.ForeColor = sColor
For i = DrawAncho - 1 To NLinea * 2 Step 2
    Frm.Line (i, i)-(Frm.ScaleWidth - 1 - i, Frm.ScaleHeight - 1 - i), , B
Next i

Frm.ScaleMode = OldEscala

Frm.AutoRedraw = Restaura

End Sub

'#10. Obtener el nombre de un archivo(s) desde Arrastrar y Soltar
'Agosto 22 de 1998
'
'Resulta fácil dar la capacidad de obtener el nombre de un archivo arrastrado desde MS Explorer. P.e., en un TextBox, fijar la propiedad OLEDropMode = 1 -Manual, y agregar esta líneas al evento OLEDragDrop:
'
'Private Sub Text1_OLEDragDrop( _
'Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single
')
'On Error Resume Next
'Text1 = Data.Files(1)
'End Sub
'
'Podemos otearen varios nombres arrastrados aprovechando el array Data.Files (conveniente un control multidatos como Grid).

Public Sub PComboLargo(cboCombo As ComboBox, lngWidth As Long)
    SendMessage cboCombo.hwnd, &H160, lngWidth, 0&
End Sub
Public Sub PImprimirPorLinea(qControl As TextBox)
    ' Este procedimiento tomará cada línea de un textbox multiline  (23/Ene/00)
    ' y lo imprimirá en la impresora predeterminada
    '
    ' El parámetro qControl, será el TextBox a usar, en este caso no es necesario
    ' ya que sólo tenemos un TextBox, pero si se usaran varios...
    ' sería un procedimiento de uso genérico...
    '
    Dim i As Long, k As Long
    Dim L1 As Long, L2 As Long
    ' Constantes para usar con SendMessage
    Const EM_GETLINECOUNT = &HBA
    Const EM_LINEFROMCHAR = &HC9
    Const EM_LINELENGTH = &HC1
    Const EM_LINEINDEX = &HBB   '--- Faltaba esta declaración       (21/Abr/00)

    ' Número de líneas del TextBox
    k = SendMessage(qControl.hwnd, EM_GETLINECOUNT, 0, 0&)

    Printer.Print ""
    For i = 0 To k - 1
        ' Primer carácter de la línea actual
        L1 = SendMessage(qControl.hwnd, EM_LINEINDEX, i, 0&) + 1
        ' Longitud de la línea actual
        L2 = SendMessage(qControl.hwnd, EM_LINELENGTH, L1, 0&)
        ' Imprimimos el trozo de texto que representa a una línea
        Printer.Print Mid$(qControl.Text, L1, L2)
    Next
    ' Le indicamos que ya no hay más que imprimir
    Printer.EndDoc
End Sub
