VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 1  'vbSimpleBound
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPadron"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const strModulo = "clsPadron"
Private objFunciones As ClsFunciones

Public Ubicado As Boolean
Public DNI As String
Public Libro As String
Public Letra As String
Public Nombre As String
Public ApellidoPaterno As String
Public ApellidoMaterno As String
Public Activo As String
Public ActivoDescripcion As String
Public Sexo As String
Public SexoDescripcion As String
Public Ubigeo As String
Public Region As String
Public Provincia As String
Public Distrito As String
Public FechaNacimientoDescripcion As String
Public FechaNacimiento As String
Public Rs As ADODB.Recordset

Public Mensaje As String

Public Function Consulta(Optional strDNI As String, _
    Optional strNombre As String = "", _
    Optional strApellidoPaterno As String = "", _
    Optional strApellidoMaterno As String = "", _
    Optional intIDRegion As Integer = 0, _
    Optional intIDProvincia As Integer = 0, _
    Optional intIDDistrito As Integer = 0, Optional bolMensaje As Boolean = True) As Integer
    
    On Error GoTo ControlErrores
    
    Dim strCriterio As String, flDispensas As Boolean
    Dim cmd As ADODB.Command
    
    strCriterio = ""
    Ubicado = False
    
    If Trim(strDNI) = "" And Trim(strNombre) = "" And Trim(strApellidoPaterno) = "" And _
    Trim(strApellidoMaterno) = "" And intIDRegion = 0 And intIDProvincia = 0 And _
    intIDDistrito = 0 Then
    MsgBox ("Faltan ingresar parametros")
    Exit Function
End If

Set cmd = New ADODB.Command

cmd.ActiveConnection = Conexion
cmd.CommandType = adCmdStoredProc

cmd.CommandText = "CONSULTA.Pa_Consulta_Padron"
cmd.Parameters.Append cmd.CreateParameter("v_DNI", adChar, adParamInput, 8, strDNI)
cmd.Parameters.Append cmd.CreateParameter("v_NOMBRE", adVarChar, adParamInput, 35, Trim$(UCase(strNombre)))
cmd.Parameters.Append cmd.CreateParameter("v_APELLIDOPATERNO", adVarChar, adParamInput, 40, Trim$(UCase(strApellidoPaterno)))
cmd.Parameters.Append cmd.CreateParameter("v_APELLIDOMATERNO", adVarChar, adParamInput, 40, Trim(UCase(strApellidoMaterno)))

cmd.Parameters.Append cmd.CreateParameter("v_UBIREGION", adChar, adParamInput, 2, String(2 - Len(Trim$(intIDRegion)), "0"))
cmd.Parameters.Append cmd.CreateParameter("v_UBIPROVINCIA", adChar, adParamInput, 2, String(2 - Len(Trim$(intIDProvincia)), "0"))
cmd.Parameters.Append cmd.CreateParameter("v_UBIDISTRITO", adChar, adParamInput, 2, String(2 - Len(Trim$(intIDDistrito)), "0"))

Set Rs = cmd.Execute

If Rs.RecordCount <> 0 Then
    If Trim(Rs!ApellidoPaterno) = "" And Trim(Rs!ApellidoMaterno) = "" And Trim(Rs!Nombre) = "" Then
        MsgBox "Por favor consultar en la web de la RENIEC, falla en el Padrón"
        Exit Function
    End If
    'Mensaje de Advertencia si no ha sido encontrado en el Padron
    Ubicado = True
    
    DNI = "" & Rs!DNI
    Libro = "" & Rs!Libro
    Letra = "" & Rs!Letra
    Nombre = "" & objFunciones.ReemplazarCaracter(Trim("" & Rs!Nombre))
    ApellidoPaterno = "" & objFunciones.ReemplazarCaracter(Trim("" & Rs!ApellidoPaterno))
    ApellidoMaterno = "" & objFunciones.ReemplazarCaracter(Trim("" & Rs!ApellidoMaterno))
    Activo = "" & Rs!Activo
    If Trim(Activo) = "" Then
        ActivoDescripcion = "ACTIVO"
    ElseIf Trim(Activo) = "I" Then
        ActivoDescripcion = "INACTIVO"
    End If
    
    SexoDescripcion = "" & Rs!Sexo
    
    If Trim(SexoDescripcion) = "MASCULINO" Then
        Sexo = "1"
    ElseIf Trim(SexoDescripcion) = "FEMENINO" Then
        Sexo = "2"
    End If
    
    Ubigeo = "" & Rs!Ubigeo
    Region = "" & Trim(Rs!Region)
    Provincia = "" & Trim(Rs!Provincia)
    Distrito = "" & Trim(Rs!Distrito)
    If Len(Trim(Rs!FechaNacimiento)) >= 8 Then
        FechaNacimiento = "" & Rs!FechaNacimiento
        FechaNacimientoDescripcion = "" & Rs!FechaNacimientoDescripcion
    End If
Else
    
    If bolMensaje = True Then
        
        MsgBox ("Ciudadano no encontrado")
        
    End If
    
End If

Exit Function

ControlErrores:

MostrarError Err, strModulo, "Conexion"


End Function


Private Sub Class_Initialize()
    Ubicado = False
    Set Rs = New ADODB.Recordset
    Set objFunciones = New ClsFunciones
End Sub

'Public Sub Excel(Optional varDNI As String, _
'                  Optional varNombre As String, _
'                  Optional varApellidoPaterno As String, _
'                  Optional varApellidoMaterno As String, _
'                  Optional varIDRegion As Integer, _
'                  Optional varIDProvincia As Integer, _
'                  Optional varIDDistrito As Integer)
'
'  Dim varSql As String, objConexion As ClsConexion, varCriterio As String
'
'  Set objConexion = New ClsConexion
'  varCriterio = ""
'  Ubicado = False
'
'  If Trim(varNombre) <> "" Then
'     varCriterio = " AND Padron.Padron.nombre like '%" & Trim$(UCase(varNombre)) & "%' "
'  End If
'
'  If Trim(varApellidoPaterno) <> "" Then
'     varCriterio = varCriterio & " AND Padron.Padron.apepat = '" & Trim$(UCase(varApellidoPaterno)) & "' "
'  End If
'
'  If Trim(varApellidoMaterno) <> "" Then
'     varCriterio = varCriterio & " AND Padron.Padron.apemat = '" & Trim$(UCase(varApellidoMaterno)) & "' "
'  End If
'
'  If Trim(varDNI) <> "" Then
'     varCriterio = varCriterio & " AND Padron.Padron.numdle = '" & Trim(varDNI) & "' "
'  End If
'
'  If Val(Trim(varIDRegion)) <> 0 Then
'     varCriterio = varCriterio & " AND Padron.Padron.coddep = '" & String(2 - Len(Trim(varIDRegion)), "0") & Trim(varIDRegion) & "'"
'  End If
'
'  If Val(Trim(varIDProvincia)) <> 0 Then
'     varCriterio = varCriterio & " AND Padron.Padron.codpro = '" & String(2 - Len(Trim(varIDProvincia)), "0") & Trim(varIDProvincia) & "'"
'  End If
'
'  If Val(Trim(varIDDistrito)) <> 0 Then
'     varCriterio = varCriterio & " AND Padron.Padron.coddis = '" & String(2 - Len(Trim(varIDDistrito)), "0") & Trim(varIDDistrito) & "'"
'  End If
'
'  If Trim(varCriterio) = "" Then
'     MsgBox ("No se Hizo Ninguna Consulta")
'     Exit Sub
'  End If
'
'  varSql = objFunciones.Parametros("SELECT PADRON.PADRON.numdle AS DNI, " & _
'  "PADRON.PADRON.digver AS Letra, PADRON.PADRON.numlib AS Libro, " & _
'  "PADRON.PADRON.coddep ||  PADRON.PADRON.codpro ||  PADRON.PADRON.coddis  AS Ubigeo, " & _
'  "PADRON.PADRON.nombre AS Nombre, PADRON.PADRON.apepat AS ApellidoPaterno, " & _
'  "PADRON.PADRON.apemat AS ApellidoMaterno, PADRON.PADRON.codgri AS codgri, " & _
'  "PADRON.PADRON.codstr AS Activo, PADRON.PADRON.tipdoc AS TipoDocumento, " & _
'  "DECODE(PADRON.PADRON.codsex,1,'MASCULINO',2,'FEMENINO') AS Sexo, " & _
'  "PADRON.UBIGEO.nomdpt AS Region, PADRON.UBIGEO.nompro AS Provincia, " & _
'  "PADRON.UBIGEO.nomdis AS Distrito, SUBSTR(PADRON.PADRON.fecnac,7,2) || '/' || " & _
'  "SUBSTR( PADRON.PADRON.fecnac,5,2) || '/' || " & _
'  "SUBSTR( PADRON.PADRON.fecnac,1,4) AS FechaNacimiento " & _
'  "FROM PADRON.PADRON,  PADRON.UBIGEO " & _
'  "WHERE PADRON.PADRON.codstr IS NULL And PADRON.PADRON.coddep = PADRON.UBIGEO.coddep (+) " & _
'  "AND PADRON.PADRON.codpro = PADRON.UBIGEO.codpro (+) AND " & _
'  "PADRON.PADRON.coddis = PADRON.UBIGEO.coddis (+) ?", varCriterio)
'
'   objConexion.Excel varSql
'
'End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
    Set Rs = Nothing
End Sub

Public Sub Reporte()
    If Ubicado = False Then
        MsgBox ("No existen registros en la consulta")
        Exit Sub
    End If
    
    If Rs.RecordCount > 50 Then
        MsgBox ("Muchos registros en la consulta")
        Exit Sub
    End If
    
    
    Set RepConsulta.DataSource = Rs
    
    RepConsulta.Sections("sección1").Controls("TxtLE").DataField = "DNI"
    RepConsulta.Sections("sección1").Controls("TxtApellidop").DataField = "ApellidoPaterno"
    RepConsulta.Sections("sección1").Controls("TxtApellidom").DataField = "ApellidoMaterno"
    RepConsulta.Sections("sección1").Controls("TxtNombre").DataField = "Nombre"
    RepConsulta.Sections("sección1").Controls("TxtSexo").DataField = "Sexo"
    
    RepConsulta.Sections("sección1").Controls("TxtFechaNacimiento").DataField = "FechaNacimiento"
    RepConsulta.Sections("sección1").Controls("TxtDepartamento").DataField = "Region"
    RepConsulta.Sections("sección1").Controls("TxtProvincia").DataField = "Provincia"
    RepConsulta.Sections("sección1").Controls("TxtDistrito").DataField = "Distrito"
    
    On Error Resume Next
    Call VerReporte(RepConsulta, "")
    On Error GoTo 0
    
    
    
    
End Sub
Private Sub VerReporte(Reporte As Object, DETALLE As String)
    'Reporte.Sections("sección2").Controls("LblEmpresa").Caption = Glo.ENTIDAD
    'Reporte.Sections("sección2").Controls("LblArea").Caption = Glo.AREA
    
    'Reporte.Sections("sección2").Controls("LblCondicion").Caption = DETALLE
    
    'Reporte.Sections("sección2").Controls("LblFecha").Caption = "%D" & "  " & "%T"
    'Reporte.Sections("sección2").Controls("LblPagina").Caption = "Página " & "%p"
    
    Reporte.LeftMargin = 1000
    Reporte.RightMargin = 1000
    Reporte.TopMargin = 1000
    Reporte.BottomMargin = 1000
    Reporte.ReportWidth = 9700
    
    
    Reporte.Show vbModal
    
End Sub

Private Function Conexion() As ADODB.Connection
    On Error GoTo ControlErrores
    Dim Cn As ADODB.Connection
    Set Cn = New ADODB.Connection
    
    Cn.ConnectionString = CadenaConexion
    Cn.Provider = "MSDataShape.1"
    Cn.CursorLocation = adUseClient
    
    Cn.Open
    Set Conexion = Cn
    Exit Function
ControlErrores:
    
    MostrarError Err, strModulo, "Conexion"
    Set Conexion = Cn
End Function


Private Function CadenaConexion() As String
    CadenaConexion = "Data Provider=MSDAORA.1;Password=dispensa;User ID=dispensa; Data Source=opint.DOMINTERN0JNE.LOCAL;Persist Security Info=True"
End Function



