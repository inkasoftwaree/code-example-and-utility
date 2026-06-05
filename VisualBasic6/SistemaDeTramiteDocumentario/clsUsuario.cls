VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 2  'vbComplexBound
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsUsuarioe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo = "clsContactos"
Private objFunciones As ClsFunciones, strSql As String

Public Function Busca(strCriterio As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    strSql = "SELECT Personal.codigo As codigo,   " & _
    "Personal.fechacreacion As fechaingreso, Personal.idarea As idarea, " & _
    "Personal.nombre As nombre, Personal.apellidop As apellidop, Personal.apellidom As apellidom, " & _
    "Area.nombre As Area, TipoArea.nombre as SubArea, Personal.le As dni, " & _
    "Personal.idprofesion As idprofesion, Personal.idestadocivil As idestadocivil, " & _
    "Personal.idcargo As idcargo, Personal.direccion As direccion, " & _
    "Personal.email1 As email1, Personal.email2 As email2, Personal.web As web, " & _
    "Personal.telefono1 As telefono1, Personal.telefono2 As telefono2, " & _
    "Personal.fechanacimiento As fechanacimiento, Personal.activo As activo, " & _
    "Personal.asignacionexpediente As asignacionexpediente, Personal.usuario As usuario, " & _
    "Personal.clave, Personal.fechaexpiracion, Personal.idtipoexpediente, " & _
    "Personal.idestado, Personal.idareaenvio, Personal.idprivilegio, Personal.orden, " & _
    "Personal.fechaultimoacceso, Personal.idsubarea As idsubarea, Personal.iddefectosubarea As iddefectosubarea " & _
    "From Personal " & _
    "Left Join TipoArea On Personal.idsubarea = TipoArea.codigo " & _
    "Left Join Area On Personal.idarea = Area.codigo " & _
    "Where Personal.codigo <> 0  " & strCriterio
    
    
    Dim objConexion As New ClsConexion
    Set Busca = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Busca"
    
End Function

Public Function Actualiza(bytOpcion As Byte, _
    strNombre As String, strApellidoPaterno As String, _
    strApellidoMaterno As String, strDNI As String, _
    intIDProfesion As Integer, intIDEstadoCivil As Integer, _
    intIDCargo As Integer, intIDArea As Integer, intIDSubArea As Integer, _
    strDireccion As String, strEmail1 As String, strEmail2 As String, strWeb As String, _
    strTelefono1 As String, strTelefono2 As String, _
    strFechaNacimiento As String, bytActivo As Byte, bytExpediente As Byte, _
    strUsuario As String, strClave As String, strFechaExpiracion As String, _
    intOrden As Integer, intDefectoExpediente As Integer, intDefectoEstado As Integer, _
    intDefectoArea As Integer, intDefectoSubArea As Integer, intPrivilegio As Integer, _
    objFoto As Image, Optional intCodigo As Integer = 0) As Boolean
    
    On Error GoTo ControlErrores
    
    Dim objConexion As New ClsConexion, Rs As ADODB.Recordset, intResultado As Integer
    If strNombre = "" Then
        MsgBox ("Por favor ingrese nombre de usuario")
        Exit Function
    End If
    
    If bytOpcion = 1 Then
        
        strSql = "INSERT INTO Personal (fechacreacion?, nombre'?', apellidop'?', " & _
        "apellidom'?', le'?', idprofesion?, idestadocivil?, idcargo?, idarea?, " & _
        "idsubarea?, direccion'?', email1'?', email2'?', web'?', fechanacimiento'?', " & _
        "activo'?', asignacionexpediente'?', usuario'?', clave'?', fechaexpiracion'?', " & _
        "telefono1'?', telefono2'?', orden'?', idtipoexpediente?, idestado?, idareaenvio?, " & _
        "idprivilegio?, iddefectosubarea?)"
        
        strSql = objFunciones.Prm(strSql, "GetDate()", _
        strNombre, strApellidoPaterno, strApellidoMaterno, strDNI, _
        intIDProfesion, intIDEstadoCivil, intIDCargo, intIDArea, intIDSubArea, _
        strDireccion, strEmail1, strEmail2, strWeb, strFechaNacimiento, _
        bytActivo, bytExpediente, strUsuario, _
        strClave, strFechaExpiracion, strTelefono1, strTelefono2, intOrden, _
        intDefectoExpediente, intDefectoEstado, _
        intDefectoArea, intDefectoSubArea, intPrivilegio)
        
        objConexion.EjecutarConectados
        objConexion.CmConectado.CommandText = strSql
        objConexion.CmConectado.Execute
        
        objConexion.CmConectado.CommandText = "SELECT SCOPE_IDENTITY() AS CODIGO"
        Set Rs = objConexion.CmConectado.Execute
        
        If Rs.RecordCount <> 0 Then
            intCodigo = 0 & Rs!Codigo
        End If
        
        Actualiza = True
        
    ElseIf bytOpcion = 2 Then
        
        strSql = "Update Personal Set nombre = '?', apellidop = '?', " & _
        "apellidom = '?', le = '?', idprofesion = ?, idestadocivil = ?, idcargo = ?, " & _
        "idarea = ?, idsubarea = ?, direccion = '?', email1 = '?', email2 = '?', web = '?', " & _
        "fechanacimiento = ?, activo = '?', asignacionexpediente = '?', usuario = '?', " & _
        "clave = '?', fechaexpiracion = '?', telefono1 = '?', telefono2 = '?', orden = ?, " & _
        "idtipoexpediente = ?, idestado = ?, idareaenvio = ?, iddefectosubarea = ?, idprivilegio = ? " & _
        "Where codigo = ?"
        
        intResultado = objConexion.Actualizacion( _
        objFunciones.Prm(strSql, _
        strNombre, strApellidoPaterno, strApellidoMaterno, strDNI, _
        intIDProfesion, intIDEstadoCivil, intIDCargo, intIDArea, intIDSubArea, _
        strDireccion, strEmail1, strEmail2, strWeb, strFechaNacimiento, _
        bytActivo, bytExpediente, strUsuario, strClave, strFechaExpiracion, _
        strTelefono1, strTelefono2, intOrden, intDefectoExpediente, intDefectoEstado, _
        intDefectoArea, intDefectoSubArea, intPrivilegio, intCodigo))
        
        Actualiza = True
        
    End If
    
    Set objConexion = Nothing
    
    InsertarImagen intCodigo, objFoto
    
    Exit Function
ControlErrores:
    MostrarError Err, strModulo, "Actualiza"
    Set objConexion = Nothing
    
    
End Function




Private Sub InsertarImagen(intCodigo As Integer, imgImagen As Image)
    
    Dim loR As New Recordset, objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Dim lnNumero
    Dim fl As Long, I As Long
    Dim Fragment As Long
    Dim Chunks
    Dim varChunk() As Byte
    If imgImagen.Picture = 0 Then
        strSql = "UPDATE Personal SET foto = NULL WHERE codigo = " & intCodigo & " "
        objConexion.Actualizacion (strSql)
        GoTo 10
    End If
    
    strSql = " SELECT codigo, foto FROM Personal WHERE Codigo = " & intCodigo & ""
    loR.Open strSql, objConexion.Conexion, adOpenKeyset, adLockOptimistic
    
    If loR.EOF Then
        MsgBox ("Registro no encontrado, por favor reintente de nuevo")
        GoTo 10
    End If
    
    SavePicture imgImagen.Picture, "pictemp"
    lnNumero = FreeFile
    Open "pictemp" For Binary Access Read As lnNumero
    
    'El fichero hay que partirlo en trozos....
    fl = LOF(lnNumero)    ' Longitud de los datos en el archivo
    If fl = 0 Then Close lnNumero: Exit Sub
    Chunks = fl \ 16384
    Fragment = fl Mod 16384
    'limpiamos el campo por si acaso...
    loR!foto.AppendChunk Null
    ReDim varChunk(Fragment)
    'Tomo un trozo del tamaño necesario
    Get lnNumero, , varChunk()
    loR!foto.AppendChunk varChunk()
    ReDim varChunk(16384)
    'y ahora los trozos que quedan todos igualitos ...
    For I = 1 To Chunks
        Get lnNumero, , varChunk()
        loR!foto.AppendChunk varChunk()
    Next I
    Close lnNumero
    'Cerramos el fichero, actualizamos y listo.....
    loR.Update
    loR.Close
    Set objConexion = Nothing
10:
End Sub

Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub

Public Sub CargaImagen(intCodigo As Integer, imgImagen As Image)
    
    Dim Rs As New Recordset, objConexion As New ClsConexion
    Set objConexion = New ClsConexion
    Dim lnNumero, lnFichero
    Dim fl As Long, I As Long
    Dim Fragment As Long
    Dim Chunks
    Dim varChunk() As Byte
    
    'Abrimos la información en el registro que nos interesa....
    Set Rs = objConexion.Consulta(" SELECT foto FROM Personal WHERE Codigo = " & intCodigo)
    If Not Rs.EOF Then ' Si no existiese el registro no hay nada que devolver....
    lnFichero = FreeFile
    fl = Rs!foto.ActualSize
    If fl = 0 Then Exit Sub
    Open "pictemp" For Binary Access Write As lnFichero
    Chunks = fl \ 16384
    Fragment = fl Mod 16384
    ReDim varChunk(Fragment)
    varChunk() = Rs!foto.GetChunk(Fragment)
    Put lnFichero, , varChunk()
    For I = 1 To Chunks
        ReDim varChunk(16384)
        varChunk() = Rs!foto.GetChunk(16384)
        Put lnFichero, , varChunk()
    Next I
    
    
    imgImagen.Picture = LoadPicture("pictemp")
    
    Close lnFichero
    
    On Local Error Resume Next
    If Len(Dir$("pictemp")) Then
        Kill "pictemp"
    End If
    Err = 0
    
End If

Rs.Close

Set objConexion = Nothing
Set Rs = Nothing
End Sub
Public Function Eliminar(intCodigo As Integer) As Boolean
    Eliminar = False
    If MsgBox("¿Seguro(a) desea eliminar el Registro?", vbQuestion + 4) = 6 Then
        Dim objConexion  As ClsConexion
        Set objConexion = New ClsConexion
        objConexion.Actualizacion ("DELETE  FROM Personal WHERE codigo = " & intCodigo)
        Set objConexion = Nothing
        Eliminar = True
    End If
    
End Function

Function Criterio(ByVal intIDProfesion As Integer, _
    ByVal intIDCargo As Integer, _
    ByVal intIDArea As Integer, _
    ByVal intIDSubArea As Integer, _
    ByVal intIDEstadoCivil As Integer, _
    ByVal strNombre As String, _
    ByVal strApellidoPaterno As String, _
    ByVal strApellidoMaterno As String, _
    ByVal strDNI As String, _
    ByVal strEmail As String, _
    ByVal strUsuario As String, _
    ByVal byActivo As Byte, _
    ByVal bytExpediente As Byte, _
    ByVal strTelefono As String) As Variant
    
    Dim strCriterio As String
    
    If intIDProfesion <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idprofesion = " & intIDProfesion & ") "
    End If
    
    If intIDCargo <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idcargo = " & intIDCargo & ") "
    End If
    
    If intIDArea <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idarea = " & intIDArea & ") "
    End If
    
    If intIDSubArea <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idsubarea = " & intIDSubArea & ") "
    End If
    
    If intIDEstadoCivil <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idestadocivil = " & intIDEstadoCivil & ") "
    End If
    
    If strNombre <> "" Then
        strCriterio = strCriterio & " AND Personal.nombre LIKE '%" & strNombre & "%' "
    End If
    
    If bytExpediente > 0 Then
        strCriterio = strCriterio & " AND Personal.asignacionexpediente = '" & bytExpediente & "' "
    End If
    
    If byActivo > 0 Then
        strCriterio = strCriterio & " AND Personal.activo = '" & byActivo & "' "
    End If
    
    
    If strApellidoPaterno <> "" Then
        strCriterio = strCriterio & " AND Personal.apellidop LIKE '%" & strApellidoPaterno & "%' "
    End If
    
    If strApellidoMaterno <> "" Then
        strCriterio = strCriterio & " AND Personal.apellidom LIKE '%" & strApellidoMaterno & "%' "
    End If
    
    If strUsuario <> "" Then
        strCriterio = strCriterio & " AND Personal.usuario LIKE '%" & strUsuario & "%' "
    End If
    
    If strEmail <> "" Then
        strCriterio = strCriterio & " AND (Personal.email1 LIKE '%" & strEmail & "%' OR Personal.email2 Like '%" & strEmail & "%') "
    End If
    
    If strTelefono <> "" Then
        strCriterio = strCriterio & " AND (Personal.telefono1 LIKE '%" & strTelefono & "%' Or Personal.telefono2 LIKE '%" & strTelefono & "%') "
    End If
    
    Criterio = Array(strCriterio, "")
    
    If Trim(strCriterio) = "" Then
        MsgBox ("Por favor Ingrese Algun Criterio")
        Criterio = Array("Nancy", "Nancy")
    End If
    
End Function

