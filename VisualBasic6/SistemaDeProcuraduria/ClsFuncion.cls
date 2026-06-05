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
Private Declare Function ShellAbout Lib "shell32.dll" Alias "ShellAboutA" (ByVal hwnd As Long, ByVal szApp As String, ByVal szOtherStuff As String, ByVal hIcon As Long) As Long 'DEL FORMULARIO aCERCA DE
Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long 'DESPLIEGA UN COMBO BOX
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Const SW_NORMAL = 1

Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long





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
    Dim I As Integer
    Dim oMyTextBox As Object
    Set oMyTextBox = Screen.ActiveControl
    If TypeName(oMyTextBox) = "TextBox" Then
        I = Len(oMyTextBox.Text)
        oMyTextBox.SelStart = 0
        oMyTextBox.SelLength = I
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
Public Sub UnCombo_Change(ByVal sText As String, elCombo As ComboBox, Optional sCero As Boolean = False)
    Dim I As Integer, L As Integer, Encontro As Boolean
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
            For I = 0 To .ListCount - 1
                If StrComp(sText, Left$(.List(I), L), 1) = 0 Then
                    .ListIndex = I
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
        If Left(Trim(MiControl.Tag), 4) = "Dato" Or Right(Trim(MiControl.name), 2) = "ID" Then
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
            ElseIf TypeName(MiControl) = "cCbo" Then
                MiControl.Codigo = 0
            Else
                MiControl.Enabled = varActivo
            End If
        ElseIf Trim(MiControl.Tag) = "actualiza" Then
            MiControl.Visible = tDefecto.PrivilegioActualizacion
        ElseIf TypeName(MiControl) = "Toolbar" Then
            Dim I As Integer
            For I = 1 To MiControl.Buttons.Count
                If MiControl.Buttons(I).Tag = "actualiza" Then
                    MiControl.Buttons(I).Visible = tDefecto.PrivilegioActualizacion
                ElseIf MiControl.Buttons(I).Tag = "reporte" Then
                    MiControl.Buttons(I).Visible = tDefecto.PrivilegioReporte
                End If
            Next I
        End If
    Next
End Sub


Public Sub PGrid(sForm As Object, sCol As Integer, sWidth As Integer, Optional sCap As String)
    Dim I As Integer
    With sForm.DataGrid1
        If sCol = -1 Then
            For I = 0 To sWidth
                .Columns(I).Width = 0
            Next I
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

Public Function ReemplazarCaracter(strPalabra As String) As String
    
    strPalabra = Replace(strPalabra, "'", "´", , -1)
    strPalabra = Replace(strPalabra, "?", "¿", , -1)
    strPalabra = Replace(strPalabra, Chr(0), Chr(32))
    strPalabra = Replace(strPalabra, "Ð", "Ñ")
    strPalabra = Trim$(strPalabra)
    'strPalabra = Replace(strPalabra, "Á", "A")
    'strPalabra = Replace(strPalabra, "É", "E")
    'strPalabra = Replace(strPalabra, "Í", "I")
    'strPalabra = Replace(strPalabra, "Ó", "O")
    'strPalabra = Replace(strPalabra, "Ú", "U")
    
    ReemplazarCaracter = strPalabra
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



Public Sub PDibujaTexto(Frm As Form, sTexto As String, x As Integer, Y As Integer)
    
    Dim OldEscala As Integer, OldColorFuente As Long
    OldEscala = Frm.ScaleMode
    OldColorFuente = Frm.ForeColor
    If Frm.ScaleMode <> vbTwips Then Frm.ScaleMode = vbTwips
    Frm.ZOrder 0
    Frm.ForeColor = RGB(32, 32, 32)
    Frm.Font.name = "Arial"
    Frm.Font.Size = 20
    Frm.CurrentX = x
    Frm.CurrentY = Y
    Frm.Print sTexto
    Frm.ForeColor = RGB(255, 255, 255)
    Frm.CurrentX = x - 35
    Frm.CurrentY = Y - 45
    Frm.Print sTexto
    Frm.ForeColor = vbYellow
    Frm.CurrentX = x - 25
    Frm.CurrentY = Y - 35
    Frm.Print sTexto
    Frm.ScaleMode = OldEscala
    Frm.ForeColor = OldColorFuente
    
End Sub

Public Sub PDibujaBorde(Frm As Form, NLinea As Integer)
    
    Dim I As Integer, Restaura As Boolean, OldEscala As Integer
    Const DrawAncho = 2
    
    OldEscala = Frm.ScaleMode
    
    Frm.ScaleMode = vbPixels
    
    Restaura = Frm.AutoRedraw
    
    Frm.AutoRedraw = True
    Frm.ForeColor = vbBlack
    For I = DrawAncho - 1 To NLinea * 2 Step 2
        Frm.Line (I, I)-(Frm.ScaleWidth - 1 - I, Frm.ScaleHeight - 1 - I), , B
    Next I
    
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

Public Function Encripta(ByVal varPalabra) As String
    Dim I As Integer, Caracter As String, Aleatorio As Integer, PalabraNueva As String
    PalabraNueva = ""
    For I = 1 To Len(varPalabra)
        Caracter = ""
        Aleatorio = Int((20 * Rnd()) + 1)
        If Chr(Asc(Mid(varPalabra, I, 1)) + Aleatorio) = "?" Then
            Aleatorio = Aleatorio + 1
        End If
        Caracter = Chr(Asc(Mid(varPalabra, I, 1)) + Aleatorio) & Chr(255 - Aleatorio)
        PalabraNueva = PalabraNueva & Caracter
    Next I
    Encripta = Chr(174) & StrReverse(PalabraNueva)
End Function

Public Function Desencripta(ByVal varPalabra) As String
    Dim I As Integer, Caracter As String, PalabraNueva As String
    On Error GoTo ControlErrores
    PalabraNueva = ""
    If Left(varPalabra, 1) <> Chr(174) Then
        Err.Raise 1
    End If
    varPalabra = Mid(varPalabra, 2)
    For I = 1 To Len(varPalabra) Step 2
        Caracter = Chr(Asc(Mid(varPalabra, I, 1)) - (255 - Asc(Mid(varPalabra, I + 1, 1))))
        PalabraNueva = PalabraNueva & Caracter
    Next I
    Desencripta = StrReverse(PalabraNueva)
    Exit Function
ControlErrores:
    Desencripta = Err.Description
    Err.Clear
    Exit Function
    
    Resume Next
End Function
Public Sub QuitarMenuFormulario(varhWndFormulario As Long)
    RemoveMenu GetSystemMenu(varhWndFormulario, 0), 6, &H400
End Sub

Public Function Prm(Texto As String, ParamArray Params() As Variant)
    
    Dim ptr As Long, strTipoConsulta As String
    Dim rtn As String
    Dim Param As Variant
    rtn = Texto
    ptr = 1
    
    If UCase(Left$(Trim$(Texto), 6)) <> "INSERT" And Left$(Trim$(Texto), 1) <> "?" Then
        For Each Param In Params()
            ptr = InStr(ptr, rtn, "?")
            If ptr Then
                If Mid(rtn, ptr - 1, 1) = "'" Then
                    Param = ReemplazarCaracter(Trim$(Param))
                End If
                rtn = Left$(rtn, ptr - 1) & Param & Mid$(rtn, 1 + ptr)
            End If
        Next
        
    ElseIf UCase(Left$(Trim$(Texto), 7)) = "?INSERT" Then
        rtn = Mid$(Trim$(rtn), 2)
        For Each Param In Params()
            ptr = InStr(ptr, rtn, "?")
            If ptr Then
                If Mid(rtn, ptr - 1, 1) = "'" Then
                    Param = ReemplazarCaracter(Trim$(Param))
                End If
                rtn = Left$(rtn, ptr - 1) & Param & Mid$(rtn, 1 + ptr)
            End If
        Next
        
    ElseIf UCase(Left$(Trim$(Texto), 6)) = "INSERT" Then
        Dim strValue As String
        For Each Param In Params()
            ptr = InStr(ptr, rtn, "?")
            If ptr Then
                If Mid(rtn, ptr - 1, 1) = "'" Then
                    rtn = Left$(rtn, ptr - 2) & Mid$(rtn, 2 + ptr)
                    Param = "'" & ReemplazarCaracter(Trim(Param)) & "'"
                Else
                    rtn = Left$(rtn, ptr - 1) & Mid$(rtn, 1 + ptr)
                End If
                strValue = strValue & Param & ","
            End If
        Next
        strValue = Left(Trim$(strValue), Len(Trim$(strValue)) - 1)
        strValue = " Values (" & strValue & ") "
        rtn = rtn & strValue
    End If
    
    Prm = rtn
    
End Function
Public Function f_Leer_Archivo_Ini(tx_parrafo As String, tx_clave As String, tx_nombre_archivo) As String
    On Error GoTo ControlErrores
        Dim nu_resultado As Integer, tx_resultado As String
        tx_resultado = String$(50, " ")
        nu_resultado = GetPrivateProfileString(tx_parrafo, tx_clave, "", tx_resultado, Len(tx_resultado), App.Path & "\" & tx_nombre_archivo & ".ini")
        If nu_resultado > 0 Then
            tx_resultado = ReemplazarCaracter(tx_resultado)
        End If
        f_Leer_Archivo_Ini = tx_resultado
    Exit Function
ControlErrores:
    Err.Clear
    Resume Next
    Exit Function
End Function
