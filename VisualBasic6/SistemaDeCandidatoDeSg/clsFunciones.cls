VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsFunciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Declare Function ShellAbout Lib "SHELL32.DLL" Alias "ShellAboutA" (ByVal hwnd As Long, ByVal szApp As String, ByVal szOtherStuff As String, ByVal hIcon As Long) As Long 'DEL FORMULARIO aCERCA DE
Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long 'DESPLIEGA UN COMBO BOX
Private Declare Function ShellExecute Lib "SHELL32.DLL" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Const SW_NORMAL = 1

'**********************************Datos del Sistema******************************************************
Private Declare Sub GetSystemTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Private Declare Sub GlobalMemoryStatus Lib "kernel32" (lpbuffer As MEMORYSTATUS)
Private Declare Sub GetSystemInfo Lib "kernel32" (lpSystemInfo As SYSTEM_INFO)
Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpbuffer As String, nSize As Long) As Long
Private Declare Function GetComputerName Lib "kernel32.dll" Alias "GetComputerNameA" (ByVal lpbuffer As String, nSize As Long) As Long

Private Type SYSTEMTIME
        wAño As Integer
        wMes As Integer
        wDiaOfWeek As Integer
        wDia As Integer
        wHora As Integer
        wMinuto As Integer
        wSegundo As Integer
        wMilisegundo As Integer
End Type
Dim hTiempoSistema As SYSTEMTIME

Private Type MEMORYSTATUS
        dwLength As Long
        dwMemoryLoad As Long
        dwTotalPhys As Long
        dwAvailPhys As Long
        dwTotalPageFile As Long
        dwAvailPageFile As Long
        dwTotalVirtual As Long
        dwAvailVirtual As Long
End Type
Dim hMemoria As MEMORYSTATUS
Private Type SYSTEM_INFO
        dwOemID As Long
        dwPageSize As Long
        lpMinimumApplicationAddress As Long
        lpMaximumApplicationAddress As Long
        dwActiveProcessorMask As Long
        dwNumberOrfProcessors As Long
        dwProcessorType As Long
        dwAllocationGranularity As Long
        dwReserved As Long
End Type
Dim hSistema As SYSTEM_INFO

'***********************************************Fin de Datos del Sistema****************************

'***********************************************Rutina del ComBox**************************
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long
'***********************************************Fin de Rutinas del ComboBox****************************

'*********************************Version del sistema operativo*************************************************
Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long
Private Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformId As Long
    szCSDVersion As String * 128
End Type
'*****************************************Fin de Version del Sistema Operativo*********************


'*****************************************Desactivar el Boton X del Formulario***************************
 'Const MF_BYPOSITION = &H400
 Private Declare Function GetSystemMenu Lib "user32" (ByVal hwnd As Long, ByVal bRevert As Long) As Long
 Private Declare Function RemoveMenu Lib "user32" (ByVal hMenu As Long, ByVal nPosition As Long, ByVal wFlags As Long) As Long
'*****************************************Fin de Desactivar el Boton X del Formulario***************************


Public Combo1Borrado As Boolean 'Procedimiento del Combo Deplegable
Public Sub DespliegaComboBox(varHwnd As Long)
   Dim Resp
   Resp = SendMessageLong(varHwnd, &H14F, True, 0)
End Sub

Public Sub SeleccionarTexto()
    Dim i As Integer
    Dim oMyTextBox As Object
    Set oMyTextBox = Screen.ActiveControl
    If TypeName(oMyTextBox) = "TextBox" Then
        i = Len(oMyTextBox.Text)
        oMyTextBox.SelStart = 0
        oMyTextBox.SelLength = i
    End If
    
End Sub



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
Public Sub ActualizaObjeto(varForm As Form, Optional varBlanqueo As Boolean = False, _
             Optional varActivo As Boolean = False)

    Dim varColor As String, MiControl As Control
    If varActivo = True Then
       varColor = &H40&
     ElseIf varActivo = False Then
       varColor = &H0&
    End If

    For Each MiControl In varForm.Controls
        If Left(Trim(MiControl.Tag), 4) = "Dato" Or Right(Trim(MiControl.Name), 2) = "ID" Then
           If TypeName(MiControl) = "ComboBox" Then
              If varBlanqueo = True Then
                 MiControl.ListIndex = 0
              End If
              'MiControl.BackColor = varcolor
              MiControl.Locked = Not varActivo
             ElseIf TypeName(MiControl) = "TextBox" Or TypeName(MiControl) = "RichTextBox" Then
              If varBlanqueo = True Then
                  MiControl.Text = ""
              End If
              'MiControl.BackColor = varcolor
              MiControl.Locked = Not varActivo
             ElseIf TypeName(MiControl) = "Label" Then
              If varBlanqueo = True Then
                  MiControl.Caption = ""
                  MiControl.ToolTipText = ""
                  MiControl.Tag = ""
              End If
              'MiControl.BackColor = varcolor
             ElseIf TypeName(MiControl) = "OptionButton" Then
              If varBlanqueo = True Then
                  MiControl.Value = False
              End If
              MiControl.Enabled = varActivo
             ElseIf TypeName(MiControl) = "CheckBox" Then
              If varBlanqueo = True Then
                 MiControl.Value = 0
              End If
              MiControl.Enabled = varActivo
             ElseIf TypeName(MiControl) = "Image" Or TypeName(MiControl) = "PictureBox" Then
              If varBlanqueo = True Then
                 MiControl.Picture = Nothing
                 MiControl.ToolTipText = ""
              End If
             Else
              MiControl.Enabled = varActivo
           End If
         ElseIf Trim(MiControl.Tag) = "Edita" Then
           'MiControl.Visible = Glo.PRIVILEGIOEDITA
         ElseIf Trim(MiControl.Tag) = "Graba" Then
           'MiControl.Visible = Glo.PRIVILEGIOGRABA
         ElseIf Trim(MiControl.Tag) = "Elimina" Then
           'MiControl.Visible = Glo.PRIVILEGIOELIMINA
         ElseIf TypeName(MiControl) = "Toolbar" Then
           Dim i As Integer
           For i = 1 To MiControl.Buttons.Count
'               If MiControl.Buttons(i).Tag = "Edita" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOEDITA
'                ElseIf MiControl.Buttons(i).Tag = "Graba" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOGRABA
'                ElseIf MiControl.Buttons(i).Tag = "EditaGraba" And Glo.PRIVILEGIOEDITA = False And Glo.PRIVILEGIOGRABA = False Then
'                  MiControl.Buttons(i).Visible = False
'                ElseIf MiControl.Buttons(i).Tag = "Elimina" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOELIMINA
'                ElseIf MiControl.Buttons(i).Tag = "Reporte" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOReporte
'                ElseIf MiControl.Buttons(i).Tag = "Word" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOWord
'                ElseIf MiControl.Buttons(i).Tag = "Excel" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOExcel
'                ElseIf MiControl.Buttons(i).Tag = "Seleccion" Then
'                  MiControl.Buttons(i).Visible = Glo.PrivilegioSeleccion
'                ElseIf MiControl.Buttons(i).Tag = "Mantenimiento" Then
'                  MiControl.Buttons(i).Visible = Glo.PRIVILEGIOMENUSISTEMA
'               End If
           Next i
        End If
    Next
End Sub


Public Sub PGrid(sForm As Object, sCol As Integer, sWidth As Integer, Optional sCap As String)
  Dim i As Integer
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


Public Function Numeros(ByVal varAscii As Byte, Optional varMinimo As Double = -1, _
       Optional varMaximo As Double = -1) As Byte 'Funcion para ingresar solo numeros
    Dim OTexto As Object, varValor As Double
    Set OTexto = Screen.ActiveControl
 
    If TypeName(OTexto) = "TextBox" Then
       If varAscii = 8 Then
          ElseIf (Len(Trim(OTexto)) > 1 And varAscii = 45) Or varAscii = 47 Or varAscii = 46 Then
           varAscii = 0
         ElseIf (varAscii < 44 Or varAscii > 57) Then
           varAscii = 0
        End If
        Numeros = varAscii
        

        If (Trim(OTexto.Text) <> "" And Trim(OTexto.Text) <> "-" And varAscii <> 0 And varAscii <> 8) Then
           varValor = Trim(OTexto.Text) & Chr(varAscii)
           
           If varMinimo <> 1 And varValor < varMinimo Then
                Numeros = 0
               MsgBox ("El valor minimo a ingresar es " & varMinimo)
           End If
           
           If varMaximo <> -1 And varValor > varMaximo Then
              Numeros = 0
              MsgBox ("El valor maximo a ingresar es " & varMaximo)
           End If
         End If
    End If
    
  ' Por ejemplo poner en el Evento KEYPREES del TextBox:
  'KeyAscii = Numeros(KeyAscii)
  'le puedes poner la cantidad maxima y la mimina
End Function

Public Function ReemplazarCaracter(varPalabra As String) As String
    varPalabra = Replace(varPalabra, "'", "´", , -1)
    varPalabra = Replace(varPalabra, "?", "¿", , -1)
    varPalabra = Replace(varPalabra, Chr(0), Chr(32))
    varPalabra = Replace(varPalabra, "Ð", "Ñ")
    ReemplazarCaracter = UCase(Trim$(varPalabra))
End Function

Public Function Sistema() As Collection

  Dim s As String, cnt&, dl&, varSistema As New Collection
  
  GetSystemTime hTiempoSistema
  varSistema.Add Item:=ReemplazarCaracter( _
                       "Hora:  " & hTiempoSistema.wHora & ":" & _
                            hTiempoSistema.wMinuto & ":" & _
                            hTiempoSistema.wSegundo & _
                            Chr(13) & Chr(10) & _
                       "Fecha: " & hTiempoSistema.wDia & "/" & _
                            hTiempoSistema.wMes & "/" & _
                            hTiempoSistema.wAño), _
                 Key:="Tiempo"
    
  GlobalMemoryStatus hMemoria
  varSistema.Add Item:=ReemplazarCaracter( _
                       "Total memroria virtual: " & hMemoria.dwTotalVirtual & Chr(13) & Chr(10) & _
                       "Total memoria física: " & hMemoria.dwTotalPhys & Chr(13) & Chr(10) & _
                       "Virtual disponible: " & hMemoria.dwAvailVirtual & Chr(13) & Chr(10) & _
                       "Física disponible: " & hMemoria.dwAvailPhys), _
                 Key:="Memoria"
        
  GetSystemInfo hSistema
  varSistema.Add Item:=ReemplazarCaracter( _
                       "Numero de Procesadores: " & hSistema.dwNumberOrfProcessors & Chr(13) & Chr(10) & _
                       "Tipo procesador: " & hSistema.dwProcessorType), _
                 Key:="Procesadores"
       
  cnt& = 199
  s = String$(200, 0)
  dl& = GetUserName(s, cnt)
  varSistema.Add Item:="" & ReemplazarCaracter(s), _
                 Key:="Usuario"
        
  cnt& = 199
  s = String$(200, 0)
  dl& = GetComputerName(s, cnt)
  varSistema.Add Item:=ReemplazarCaracter(Trim$(s)), _
                 Key:="Maquina"
                 
 '***Version de Windows
  
    Dim varSistemaOperativoInformacion As OSVERSIONINFO, PId As String, Ret As Long
    'Set the structure size
    varSistemaOperativoInformacion.dwOSVersionInfoSize = Len(varSistemaOperativoInformacion)
    'Get the Windows version
    Ret = GetVersionEx(varSistemaOperativoInformacion)
    'Chack for errors
    If Ret& = 0 Then MsgBox "Error Getting Version Information": Exit Function
    'Print the information to the form
    Select Case varSistemaOperativoInformacion.dwPlatformId
        Case 0
            PId = "Windows 32s "
        Case 1
            PId = "Windows 95/98"
        Case 2
            PId = "Windows NT "
    End Select
    
    varSistema.Add Item:=PId, _
                   Key:="SistemaOperativo"
    varSistema.Add Item:=ReemplazarCaracter(Str$(varSistemaOperativoInformacion.dwMajorVersion) + "." + LTrim(Str(varSistemaOperativoInformacion.dwMinorVersion))), _
                   Key:="VersionSistemaOperativo"
    varSistema.Add Item:=ReemplazarCaracter(Str(varSistemaOperativoInformacion.dwBuildNumber)), _
                   Key:="CompiladoSistemaOperativo"
    
  Set Sistema = varSistema
  
End Function



Public Sub PDibujaTexto(Frm As Form, sTexto As String, x As Integer, y As Integer)

    Dim OldEscala As Integer, OldColorFuente As Long
    OldEscala = Frm.ScaleMode
    OldColorFuente = Frm.ForeColor
    If Frm.ScaleMode <> vbTwips Then Frm.ScaleMode = vbTwips
    Frm.ZOrder 0
    Frm.ForeColor = RGB(32, 32, 32)
    Frm.Font.Name = "Arial"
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

Public Sub DibujaBordeFormulario(Frm As Form, NLinea As Integer)

Dim i As Integer, Restaura As Boolean, OldEscala As Integer
Const DrawAncho = 2

OldEscala = Frm.ScaleMode

Frm.ScaleMode = vbPixels

Restaura = Frm.AutoRedraw

Frm.AutoRedraw = True
Frm.ForeColor = vbBlack
For i = DrawAncho - 1 To NLinea * 2 Step 2
    Frm.Line (i, i)-(Frm.ScaleWidth - 1 - i, Frm.ScaleHeight - 1 - i), , B
Next i

Frm.ScaleMode = OldEscala

Frm.AutoRedraw = Restaura

End Sub


Public Sub AnchoComboBox(cboCombo As ComboBox, lngWidth As Long)
    SendMessage cboCombo.hwnd, &H160, lngWidth, 0&
End Sub


Public Function Parametros(Texto As String, ParamArray Params() As Variant) As String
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
  Parametros = rtn
  
End Function

Public Function Encripta(ByVal varPalabra As String) As String
    Dim i As Integer, Caracter As String, Aleatorio As Integer, PalabraNueva As String
    PalabraNueva = ""
    For i = 1 To Len(varPalabra)
        Caracter = ""
        Aleatorio = Int((3 * Rnd()) + 1)
        If Chr(Asc(Mid(varPalabra, i, 1)) + Aleatorio) = "?" Then
           Aleatorio = Aleatorio + 1
        End If
        Caracter = Chr(Asc(Mid(varPalabra, i, 1)) + Aleatorio) & Chr(255 - Aleatorio)
        PalabraNueva = PalabraNueva & Caracter
    Next i
    Encripta = Chr(174) & StrReverse(PalabraNueva)
End Function

Public Function Desencripta(ByVal varPalabra As String) As String
   Dim i As Integer, Caracter As String, PalabraNueva As String
   On Error GoTo ControlErrores
      PalabraNueva = ""
      If Left(varPalabra, 1) <> Chr(174) Then
         Err.Raise 1
      End If
      varPalabra = Mid(varPalabra, 2)
      For i = 1 To Len(varPalabra) Step 2
          Caracter = Chr(Asc(Mid(varPalabra, i, 1)) - (255 - Asc(Mid(varPalabra, i + 1, 1))))
          PalabraNueva = PalabraNueva & Caracter
      Next i
      Desencripta = StrReverse(PalabraNueva)
      Exit Function
ControlErrores:
      Desencripta = Err.Description
      Err.Clear
   On Error GoTo 0
End Function
Public Sub QuitarMenuFormulario(varhWndFormulario As Long)
     RemoveMenu GetSystemMenu(varhWndFormulario, 0), 6, &H400
End Sub
Public Sub LlamaWeb(varForm As Form, varURL As String)
   Dim x
   x = ShellExecute(varForm.hwnd, "Open", varURL, &O0, &O0, SW_NORMAL)
End Sub


Public Sub BorrarArchivosTemporales()
 On Error Resume Next
  Kill (App.Path & "\*.TMP") 'borra ARCHIVOS TEMPORALES
 On Error GoTo 0
End Sub

'Public Sub Propiedades(ByVal elForm As String, _
'                       ByVal elControl As String, _
'                       ByVal laPropiedad As String, _
'                       ByVal elValor As Variant)
'    'Los parámetros se indican como cadena de caracteres,
'    'salvo el último que indica el valor a asignar
'
'    Dim tmpForm As Form
'    Dim tForm As Form
'    Dim tControl As Control
'
'    'Recorremos la colección Forms en busca del form indicado
'    For Each tmpForm In Forms
'        'Si es el mismo nombre, este es el form que queremos
'        If tmpForm.name = elForm Then
'            'Asignarlo a la variable
'            Set tForm = tmpForm
'        End If
'    Next
'    'Si no se ha encontrado ese form, avisarlo mediante un error
'    If tForm Is Nothing Then
'        Err.Raise vbObjectError + 1000, _
'                  "Propiedades", _
'                  "No se ha hallado el form indicado por " & elForm
'
'    Else
'        'Para detectar el error de asignación del control
'        On Local Error Resume Next
'
'        'Asignamos el control deseado a la variable
'        Set tControl = tForm.Controls(elControl)
'
'        If Err Then
'            Err = 0
'            'No atrapar los errores, sino no se mostraría el nuestro...
'            On Local Error GoTo 0
'            Err.Raise vbObjectError + 1000, _
'                      "Propiedades", _
'                      "No se ha hallado el control indicado por " & elControl & _
'                      " en el form " & elForm
'        End If
'
'        'interceptamos las propiedades que podemos manipular
'    'si se deja esto de LCase(laPropiedad), los nombres deben estar en minúsculas
'    'También puedes usar Option Compare Text en el módulo.
'        Select Case LCase(laPropiedad)
'        Case "backcolor"
'            tControl.BackColor = elValor
'        Case "forecolor"
'            tControl.ForeColor = elValor
'        Case "caption"
'            tControl.Caption = elValor
'        Case "text"
'            tControl.Text = elValor
'        Case Else
'            'etc.
'        End Select
'        '
'        'En VB6 se puede usar CallByName para asignar el valor de una propiedad:
'    'evitandote todo el mogollón de comparaciones...
'        'CallByName tControl, laPropiedad, VbLet, elValor
'        '
'
'    End If
'End Sub

'Public Sub ShowForm(Optional varAparece As Boolean = False, _
'                    Optional objFormDesaparece As Form, _
'                    Optional objFormAparece As Form)
'
'
'
'    Dim i As Integer
'    If varAparece = False Then
'       i = UBound(objFormularioPadre)
'       If i = 0 Then
'          i = i + 1
'          ReDim Preserve objFormularioPadre(i)
'         Else
'          i = UBound(objFormularioPadre)
'          i = i + 1
'          ReDim Preserve objFormularioPadre(i)
'       End If
'       Set objFormularioPadre(i) = objFormDesaparece
'       Unload objFormDesaparece
'       Set objFormDesaparece = Nothing
'       objFormAparece.Show
'     ElseIf varAparece = True Then
'       Dim objFormTemp As Form
'       i = UBound(objFormularioPadre)
'       If i = 0 Then
'          Exit Sub
'       End If
'       i = UBound(objFormularioPadre)
'       Set objFormTemp = objFormularioPadre(i)
'       If i = 1 Then
'          ReDim objFormularioPadre(0)
'         Else
'          ReDim Preserve objFormularioPadre(i - 1)
'       End If
'       Unload objFormDesaparece
'       Set objFormDesaparece = Nothing
'       objFormTemp.Show
'
'    End If
'
'End Sub



