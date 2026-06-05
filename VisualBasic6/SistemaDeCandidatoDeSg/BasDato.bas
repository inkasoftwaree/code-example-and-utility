Attribute VB_Name = "BasDatos"
Option Explicit
Public Declare Function ShellAbout Lib "SHELL32.DLL" Alias "ShellAboutA" (ByVal hwnd As Long, ByVal szApp As String, ByVal szOtherStuff As String, ByVal hIcon As Long) As Long 'DEL FORMULARIO aCERCA DE
Public Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long 'DESPLIEGA UN COMBO BOX
Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" _
    (ByVal lpbuffer As String, nSize As Long) As Long ' para averiguar el usuario actual de Windows


Public Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
Public Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
Public Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long

Public Const MAX_PATH = 260

Type FILETIME
        dwLowDateTime As Long
        dwHighDateTime As Long
End Type
Type WIN32_FIND_DATA
        dwFileAttributes As Long
        ftCreationTime As FILETIME
        ftLastAccessTime As FILETIME
        ftLastWriteTime As FILETIME
        nFileSizeHigh As Long
        nFileSizeLow As Long
        dwReserved0 As Long
        dwReserved1 As Long
        cFileName As String * MAX_PATH
        cAlternate As String * 14
End Type

Public Const FILE_ATTRIBUTE_DIRECTORY = &H10
Public Const FILE_ATTRIBUTE_NORMAL = &H80


'Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long 'par ve r los daos de l disco duro
'Declaracion de Registros
Type Dato0
     RUTAIMAGEN As String
     ENTIDAD As String 'VARIABLES DE LA EMPRE
     AREA As String 'VARIABLES DE LA EMPRESA
     DIRECCION As String 'VARIABLES DE LA EMPRESA
     EMAIL As String 'VARIABLES DE LA EMPRESA
     WEB As String 'VARIABLES DE LA EMPRESA
     FECHA As String
     
     Consulta As String ' Variable de las Cosultas
     IDUSUARIO As Double
     idproceso As Double
     TIPOPROCESO As String
     IDESTADOELECTO As Double
     ESTADOELECTO As String
End Type
Public Glo As Dato0

Type Dato1
     Pin As Boolean
     Codigo As Double
     IDTIPO As Double
     TIPO As String
     DENOMINACION As String
     IDREGION As Double
     IDPROVINCIA As Double
     IDDISTRITO As Double
     REGION As String
     PROVINCIA As String
     DISTRITO As String
End Type
Public TOrganizacion As Dato1

Public Enum ETablas
    Proceso = 0
        
End Enum

Type Dato2
     Pin As Boolean
     ID As Double
     IDD As Double
     Criterio As String
     Nombre As String
     Tabla As ETablas
     Actualizo As Boolean
End Type
Public TConsulta As Dato2

Type Dato4
     Pin As Boolean
     IDLISTA As Double
     IDTIPO As Double
     TIPO As String
     IDORGANIZACION As Double
     ORGANIZACION As String
     IDREGION  As Double
     REGION As String
End Type
Public TLista As Dato4

'Declaracion de Constantes Enumerados
Public Enum EHacer
    Blanquea '0
    Activa  '1
    Ambos '2
End Enum

'Declaracion de Variables ADO
Public Cn1 As New ADODB.Connection
Public cmd As New ADODB.Command
Public Rs1 As New ADODB.Recordset
Public Rs2 As New ADODB.Recordset
Public RsA As New ADODB.Recordset
Public RsB As New ADODB.Recordset
Public RsC As New ADODB.Recordset
Public RShape As New ADODB.Recordset

Public Cn2 As New ADODB.Connection
Public RsPadron As New ADODB.Recordset
'Otras Variables Publicas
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
        elCombo.ListIndex = 0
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
Optional sActivo As Boolean = False)

    Dim sColor As String, MiControl As Control
    If sActivo = True Then
       sColor = &H40&
     ElseIf sActivo = False Then
       sColor = &H0&
    End If

    For Each MiControl In sForm.Controls
        If Trim(MiControl.Tag) = "Dato" Then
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
              MiControl.Enabled = sActivo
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

Public Function FNum(ByVal sAscii As Byte, Optional sMinimo As Double = -1, _
       Optional sMaximo As Double = -1) As Byte
    Dim OTexto As Object, sValor As Double
    Set OTexto = Screen.ActiveControl
 
    If TypeName(OTexto) = "TextBox" Or TypeName(OTexto) = "ComboBox" Then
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
End Function

Public Sub PUsuario(sNombre As String)
  If RsC.State = adStateOpen Then RsC.Close
  sSql = "SELECT codigo, tipo, usuario FROM Usuario WHERE usuario = '?'"
  RsC.Source = SQLParams(sSql, Trim(sNombre))
  RsC.Open
     
  If RsC.RecordCount <> 0 Then
  
     If Trim(RsC!TIPO) = "1" Then
        FrmPrincipal.MnuSistema.Enabled = True
        FrmPrincipal.MnuMantenimiento.Enabled = True
        FrmPrincipal.MnuReportes.Enabled = True
       ElseIf Trim(RsC!TIPO) = "2" Then
        FrmPrincipal.MnuSistema.Enabled = False
        FrmPrincipal.MnuMantenimiento.Enabled = True
        FrmPrincipal.MnuReportes.Enabled = False
        FrmPrincipal.MnuClase.Enabled = False
        FrmPrincipal.Barrita.Buttons(4).Enabled = False
        FrmPrincipal.Barrita.Buttons(5).Enabled = False
        FrmPrincipal.Barrita.Buttons(6).Enabled = False
        FrmPrincipal.Barrita.Buttons(7).Enabled = False
        FrmPrincipal.Barrita.Buttons(8).Enabled = False
       ElseIf Trim(RsC!TIPO) = "3" Then
        FrmPrincipal.MnuSistema.Enabled = False
        FrmPrincipal.MnuMantenimiento.Enabled = False
        FrmPrincipal.MnuReportes.Enabled = True
        FrmPrincipal.MnuClase.Enabled = False
        FrmPrincipal.Barrita.Buttons(4).Enabled = False
        FrmPrincipal.Barrita.Buttons(5).Enabled = False
        FrmPrincipal.Barrita.Buttons(6).Enabled = False
        FrmPrincipal.Barrita.Buttons(7).Enabled = False
        FrmPrincipal.Barrita.Buttons(8).Enabled = False
        
     End If
     Glo.IDUSUARIO = Trim(RsC!Codigo)

 
    Else
     
     MsgBox ("Usuario sin Identificar")
     
  End If
  
  RsC.Close

  
     
End Sub


Public Sub PEjecuta(sConsulta As String)
    cmd.CommandText = sConsulta
'    sConsulta = "INSERT INTO Ruta (ruta,vista) VALUES ('\\srvbrightstor\fichas\CUSCO-070000\PARURO-071000\HUANOQUITE-071005\Tikarisun\','Tikarisun')"
'    Cmd.CommandText = sConsulta
cmd.Execute
End Sub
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
Public Sub PDibujaBorde(Frm As Form, NLinea As Integer)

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
Public Sub PLlenaComboOrganizacion(MiComboBox As ComboBox)
    If TypeName(MiComboBox) = "ComboBox" Then
       MiComboBox.AddItem "NACIONAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "1"
       MiComboBox.AddItem "REGIONAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "2"
       MiComboBox.AddItem "LOCAL PROVINCIAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "3"
       MiComboBox.AddItem "LOCAL DISTRITAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "4"
    End If

End Sub
Public Sub PLlenaComboLista(MiComboBox As ComboBox)
    If TypeName(MiComboBox) = "ComboBox" Then
       MiComboBox.AddItem "REGIONAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "1"
       MiComboBox.AddItem "PROVINCIAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "2"
       MiComboBox.AddItem "DISTRITAL"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "3"
    End If

End Sub
Public Sub PLlenaComboProceso(MiComboBox As ComboBox)
    If TypeName(MiComboBox) = "ComboBox" Then
       MiComboBox.AddItem "ELECCIONES REGIONALES Y MUNICIPALES - 17 NOVIEMBRE DEL 2002"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "1"
       MiComboBox.AddItem "ELECCIONES MUNICIPALES COMPLEMENTARIAS - 6 DE JUNIO 2003"
       MiComboBox.ItemData(MiComboBox.NewIndex) = "2"
    End If
End Sub

Public Sub VerReporte(Reporte As Object, DETALLE As String)
  Reporte.Sections("sección2").Controls("LblArea").Caption = Glo.AREA
  Reporte.Sections("sección2").Controls("LblWebEmail").Caption = "Web: " & Glo.WEB & " - Em@il: " & Glo.EMAIL
  Reporte.Sections("sección2").Controls("LblProceso").Caption = Glo.TIPOPROCESO
  Reporte.Sections("sección2").Controls("LblCondicion").Caption = DETALLE
  
  Reporte.Sections("sección3").Controls("LblFecha").Caption = "%D" & "  " & "%T"
  Reporte.Sections("sección3").Controls("LblPagina").Caption = "Página " & "%p"
  
  Reporte.LeftMargin = 1000
  Reporte.RightMargin = 1000
  Reporte.TopMargin = 1000
  Reporte.BottomMargin = 1000
  Reporte.ReportWidth = 9700

  Reporte.Show vbModal
End Sub

Public Function PDirectorioExiste(ByVal Directorio As String) As Boolean

    Dim strDummy As String

    On Error Resume Next

    If Right$(Directorio, 1) <> "\" Then
        Directorio = Directorio & "\"
    End If

    strDummy = Dir$(Directorio & "*.*", vbDirectory)
    
    PDirectorioExiste = Not (strDummy = vbNullString)

    Err = 0
    
End Function



