VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSeguridad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'*********************************************Seguridad Estandar*******************************************
Option Explicit
Private Const strModulo = "clsSeguridad"
Private Const intCondigoSistema As Integer = 5
Private strSQL As String
Private ObjFunciones As ClsFunciones

Private Function Acceso(strUsuario As String) As Boolean
    
    tDefecto.PrivilegioAdministrador = False
    Acceso = False
    strSQL = "Select Personal.codigo, SisAcceso.idsistema, SisAcceso.administrador From Personal " & _
    "Left Join SisAcceso On Personal.codigo = SisAcceso.idpersonal " & _
    "Where Personal.usuario = '" & UCase(strUsuario) & "' And SisAcceso.idsistema = " & intCondigoSistema
    
    Dim objConexion As clsConexionUsuario, Rs As ADODB.Recordset
    Set objConexion = New clsConexionUsuario
    Set Rs = objConexion.Consulta(strSQL)
    If Rs.RecordCount <> 0 Then
        If Rs!idsistema = intCondigoSistema Then
            Acceso = True
            If Rs!administrador = "1" Then
                tDefecto.PrivilegioAdministrador = True
            End If
        End If
    End If
    If Acceso = False Then
        MsgBox ("El Usuario no tiene acceso al Sistema Sistema")
    End If
    Set objConexion = Nothing
    Set Rs = Nothing
    
End Function

Public Function Usuario(strUsuario As String, strClave As String, _
    Optional bolCambioClave As Boolean = False, _
    Optional strClaveNueva As String, _
    Optional strClaveNuevaConfirma As String, _
    Optional bolIngresoAutomatico As Boolean = False) As Boolean
    
    DatoComputador 'LLenar datos del computador
    
    If bolIngresoAutomatico = True Then
        strUsuario = TSistema.UsuarioMaquina
    End If
    
    If Acceso(strUsuario) = False Then
        Exit Function
    End If
    
    Dim objConexion As clsConexionUsuario, intResultado As Integer
    Set objConexion = New clsConexionUsuario
    'If bolCambioClave = False Then
        If Ingreso(strUsuario, strClave, bolIngresoAutomatico) = True Then
            strSQL = "Update SisAcceso Set ultimafechaingreso = SYSDATE, " & _
            "numeroingresos = numeroingresos + 1 Where idsistema = " & intCondigoSistema & _
            " And idpersonal = " & TUsuario.Codigo
            objConexion.Actualizacion (strSQL)
            Usuario = True
        Else
            MsgBox ("Clave y/o Usuario equivocados ó han caducado")
        End If
        '****************Cambia Clave*****************************
'    ElseIf bolCambioClave = True Then
'        If strClave <> "" And (strClaveNuevaConfirma = strClaveNueva) Then
'            If Ingreso(strUsuario, strClave) = True Then
'                intResultado = objConexion.Actualizacion( _
'                ObjFunciones.Prm( _
'                "UPDATE Personal SET clave = '?' WHERE codigo = ? ", strClaveNueva, TUsuario.Codigo _
'                ))
'                Usuario = True
'                MsgBox ("Su Clave fue cambiada con exito")
'            Else
'                MsgBox ("Clave o Usuario equivocados")
'            End If
'        Else
'            MsgBox ("Las Claves nuevas deben ser iguales o no deben estar en blanco")
'            Exit Function
'        End If
'    End If
End Function

Function Ingreso(strUsuario As String, strClave As String, _
    Optional bolIngresoAutomatico As Boolean = False) As Boolean
    
    On Error Resume Next
'    Dim dso As IADsOpenDSObject
'    Dim container As IADsContainer
'
'    Set dso = GetObject("WinNT:")
'    Set container = dso.OpenDSObject("WinNT://" & "192.168.1.11", strUsuario, strClave, 1)
'
'    If container Is Nothing Then
''       On Error Resume Next
''       Dim dso2 As IADsOpenDSObject
''       Dim container2 As IADsContainer
''       Set dso2 = GetObject("WinNT:")
''       Set container2 = dso.OpenDSObject("WinNT://" & "domintern0jne", strUsuario, strClave, 1)
''       If container2 Is Nothing Then
'           Ingreso = False
'           Exit Function
''       End If
'    End If
'
'    On Error GoTo 0
    
    Dim objConexion As clsConexionUsuario, Rs As ADODB.Recordset, intCodigoUsuario As Integer
    Set objConexion = New clsConexionUsuario
    Set Rs = New ADODB.Recordset
    
    strSQL = "SELECT  Personal.codigo, Personal.nombre, Personal.apellidop, Personal.apellidom, " & _
    "Personal.clave, Personal.fechaexpiracion, SYSDATE As fechaactual, Personal.activo,  " & _
    "Personal.idarea As idarea, Personal.idsubarea As idsubarea " & _
    "FROM Personal Where Personal.usuario = '" & UCase$(strUsuario) & "'"
    
    Set Rs = objConexion.Consulta(strSQL)
    If Rs.RecordCount <> 0 Then
        
'        If bolIngresoAutomatico = False Then
''            If UCase("" & Rs!clave) <> UCase(strClave) Then
''                Ingreso = False
''                Exit Function
''            End If
'        End If
        
        If Not IsNull(Rs!fechaexpiracion) Then
            If Rs!fechaexpiracion < Rs!fechaactual Then
                Ingreso = False
                Exit Function
            End If
        End If
        
        If Not IsNull(Rs!Activo) Then
            If Rs!Activo = "0" Then
                Ingreso = False
                Exit Function
            End If
        End If
        
        TUsuario.Codigo = 0 & Rs!Codigo
        TUsuario.NombreCompleto = "" & Rs!Nombre & " " & Rs!APELLIDOP & " " & Rs!APELLIDOM
        TUsuario.IDArea = 0 & Rs!IDArea
        TUsuario.IDSubArea = 0 & Rs!IDSubArea
        Ingreso = True
        
    End If
    
End Function
Public Sub DatoComputador()
    
    Dim objSistema As clsSistema, Sistema As Collection
    Set objSistema = New clsSistema
    Dim Rs As ADODB.Recordset
    Dim objConexiones As clsConexionUsuario, intResultado As Integer
    Set objConexiones = New clsConexionUsuario
    Set Sistema = objSistema.Sistema
    
    TSistema.NombreMaquina = Sistema("Maquina")
    TSistema.UsuarioMaquina = Sistema("Usuario")
    TSistema.IP = objSistema.IP
    TSistema.SistemaOperativo = objSistema.GetWinVer
    
    
    Set Rs = objConexiones.Consulta("SELECT codigo FROM Maquina WHERE nombre = '" & UCase(TSistema.NombreMaquina) & "'")
    If Rs.RecordCount <> 0 Then
        TSistema.IDNombreMaquina = 0 & Rs!Codigo
    Else
        intResultado = objConexiones.Actualizacion("INSERT INTO Maquina (codigo,nombre) VALUES (S_MAQUINA.NEXTVAL,'" & UCase(TSistema.NombreMaquina) & "')")
        Set Rs = objConexiones.Consulta("SELECT codigo FROM Maquina WHERE nombre = '" & UCase(TSistema.NombreMaquina) & "'")
        If Rs.RecordCount <> 0 Then
            TSistema.IDNombreMaquina = 0 & Rs!Codigo
        End If
    End If
    
    Set Rs = objConexiones.Consulta("SELECT codigo FROM Usuario WHERE nombre = '" & UCase(TSistema.UsuarioMaquina) & "'")
    If Rs.RecordCount <> 0 Then
        TSistema.IDUsuarioMaquina = 0 & Rs!Codigo
    Else
        intResultado = objConexiones.Actualizacion("INSERT INTO Usuario (codigo, nombre) VALUES (S_USUARIO.NEXTVAL, '" & UCase(TSistema.UsuarioMaquina) & "')")
        Set Rs = objConexiones.Consulta("SELECT codigo FROM Usuario WHERE nombre = '" & UCase(TSistema.UsuarioMaquina) & "'")
        If Rs.RecordCount <> 0 Then
            TSistema.IDUsuarioMaquina = 0 & Rs!Codigo
        End If
    End If
    
    Set objConexiones = Nothing
    Set objSistema = Nothing
    Set Rs = Nothing
    
End Sub

Private Sub Class_Initialize()
    Set ObjFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set ObjFunciones = Nothing
End Sub

Public Function ReporteUsuarios() As ADODB.Recordset
    On Error GoTo ControlErrores
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    strSQL = "Select Configuracion.idpersonal As idpersonal, " & _
    "T_Usuario.nombre As nombre " & _
    "From Configuracion " & _
    "Left Join T_Usuario On Configuracion.idpersonal = T_Usuario.codigo "
    
    Set ReporteUsuarios = objConexion.Consulta(strSQL)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "ReporteUsuario"
End Function
'****************************************Seguridad Personalizada **********************************************************

Public Function RefrescaRatios(intCodigo As Integer) As Boolean
    
    
    strSQL = "SELECT pactualiza, preporte, ptribunalconstitucional, " & _
    "CONSULTAEXCELEXPEDIENTE FROM Configuracion Where idpersonal = " & intCodigo
    
    Dim Rs As ADODB.Recordset, objConexion As ClsConexion, intResultado As Integer
    Set objConexion = New ClsConexion
    
    Set Rs = objConexion.Consulta(strSQL)
    
    If Rs.RecordCount <> 0 Then
        
        If Not IsNull(Rs!PActualiza) Then tDefecto.PrivilegioActualizacion = CBool(Rs!PActualiza)
        If Not IsNull(Rs!preporte) Then tDefecto.PrivilegioReporte = CBool(Rs!preporte)
        If Not IsNull(Rs!ptribunalconstitucional) Then tDefecto.PrivilegioTribunalConstitucional = CBool(Rs!ptribunalconstitucional)
        
        Dim ObjReporte As ClsReporte
        Set ObjReporte = New ClsReporte
        Dim varDinamica
        varDinamica = ObjReporte.ConsultaDinamica("" & Rs!CONSULTAEXCELEXPEDIENTE)
        tDefecto.Campos = varDinamica(0)
        tDefecto.Encabezado = varDinamica(1)
        Set ObjReporte = Nothing
        
    Else
        intResultado = objConexion.Actualizacion("INSERT INTO Configuracion (codigo,idpersonal) VALUES (S_CONFIGURACION.NEXTVAL," & TUsuario.Codigo & ")")
        
    End If
    
    Set Rs = objConexion.Consulta("SELECT * FROM Ratio")
    If Rs.RecordCount <> 0 Then
        TCorreo.Host = "" & Rs!smtp
        TCorreo.CorreoPara = "" & Rs!Correo1
        TCorreo.NombrePara = "" & Rs!Nombre1
        TCorreo.CorreoCopiaPara = "" & Rs!Correo2
        TCorreo.NombreCopiaPara = "" & Rs!Nombre2
        
        tDefecto.Direccion = "" & Rs!Direccion
        tDefecto.Titulo = "" & Rs!Titulo
        tDefecto.Telefono = "" & Rs!TELEFONO1
        tDefecto.Web = "" & Rs!email
    End If
    
    Rs.Close
    
    
    Set objConexion = Nothing
    Set Rs = Nothing

End Function



