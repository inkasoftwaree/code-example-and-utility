VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 2  'vbComplexBound
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo = "clsUsuario"
Private objFunciones As ClsFunciones, strSql As String
Public Function Edita(intCodigo As Integer) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    Dim sqlTelefono As String, sqlPersonal As String
    
    sqlPersonal = "SELECT Personal.codigo As codigo, " & _
    "Personal.fechaingreso As fechaingreso, Personal.idarea As idarea, Personal.idsubarea As idsubarea, " & _
    "Personal.nombre As nombre, Personal.apellidop As apellidop, Personal.apellidom As apellidom, " & _
    "Personal.dni As dni, Personal.idprofesion As idprofesion, Personal.idestadocivil As idestadocivil, " & _
    "Personal.idcargo As idcargo,  Personal.direccion As direccion, " & _
    "Personal.email1 As email1, Personal.email2 As email2, Personal.web As web, " & _
    "Personal.fechanacimiento As fechanacimiento , Personal.activo As activo, Personal.usuario As usuario, " & _
    "Personal.clave, Personal.fechaexpiracion, Personal.idcontrato As idcontrato, " & _
    "Personal.sexo As sexo " & _
    "From Personal Where Personal.codigo = " & intCodigo
    
    sqlTelefono = "Select Telefono.codigo As ID, Telefono.idpersonal As codigo, Telefono.idtipo As idtipo, " & _
    "TipoTelefono.nombre As tipo, Telefono.idpais As idpais, CodigoPais.nombre As pais, " & _
    "CodigoPais.codigopais As codigopais, Telefono.idarea As idarea, CodigoTelefono.nombre As area, " & _
    "CodigoTelefono.codigoarea As codigoarea, Telefono.telefono As telefono, " & _
    "Telefono.anexo As anexo " & _
    "From Telefono " & _
    "Left Join TipoTelefono On Telefono.idtipo = TipoTelefono.codigo " & _
    "Left Join CodigoPais On Telefono.idpais = CodigoPais.codigo " & _
    "Left Join CodigoTelefono On Telefono.idarea = CodigoTelefono.codigo " & _
    "Where Telefono.idpersonal = " & intCodigo
    
    strSql = "SHAPE {" & sqlPersonal & "}AS PERSONAL " & _
    "APPEND ({" & sqlTelefono & "} AS TELEFONO RELATE CODIGO TO CODIGO) "
    
    Dim objConexion As New ClsConexion
    
    Set Edita = objConexion.Consulta(strSql)
    
    Set objConexion = Nothing
    
    Exit Function
    
ControlErrores:
    
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Edita"
    
End Function


Function Busca(ByVal strCriterio As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    strSql = "SELECT DISTINCT Personal.codigo AS codigo, " & _
    "Area.nombre As area, TipoArea.nombre As subarea, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom As nombre " & _
    "From Personal " & _
    "Left Join Telefono ON Personal.codigo = Telefono.idpersonal " & _
    "Left Join TipoArea ON Personal.idsubarea = TipoArea.codigo " & _
    "Left Join Area ON Personal.idarea = Area.codigo " & _
    "Where Personal.codigo <> 0 " & strCriterio & "  Order By Area.nombre "
    Dim objConexion As New ClsConexion
    Set Busca = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
    
ControlErrores:
    
    MostrarError Err, strModulo, "Busca"
    Set objConexion = Nothing
    
    
End Function

Public Function Actualiza(bytOpcion As Byte, _
    strNombre As String, strApellidoPaterno As String, _
    strApellidoMaterno As String, strDNI As String, bytSexo As Byte, _
    intIDProfesion As Integer, intIDEstadoCivil As Integer, _
    intIDCargo As Integer, intIDArea As Integer, intIDSubArea As Integer, _
    strDireccion As String, _
    strEmail1 As String, strEmail2 As String, strWeb As String, _
    strFechaNacimiento As String, bytActivo As Byte, strUsuario As String, _
    strClave As String, strFechaExpiracion As String, intIDContrato As Integer, _
    RsTelefono As ADODB.Recordset, _
    objFoto As Image, Optional intCodigo As Integer = 0) As Integer
    
    On Error GoTo ControlErrores
    Dim objConexion As New ClsConexion, intResultado As Integer, RsCodigo As ADODB.Recordset
    If strNombre = "" Then
        Err.Raise "1000", "Actualizacion.Personal", "Falta ingresar Nombre del Personal"
    End If
    
    If bytOpcion = 1 Then
        
        If Repetido(strUsuario) = True Then
            Err.Raise "1000", "Actualizacion.Personal", "Usuario repetido"
        End If
        
        strSql = "Insert Into Personal (fechaingreso?, nombre'?', apellidop'?', " & _
        "apellidom'?', dni'?', idprofesion?, idestadocivil?, idcargo?, idarea?, idsubarea?, " & _
        "direccion'?', email1'?', email2'?', web'?', fechanacimiento?, activo'?', usuario'?', " & _
        "clave'?', fechaexpiracion?, idcontrato?, sexo'?') "
        
        strSql = objFunciones.Prm(strSql, "GETDATE()", _
        strNombre, strApellidoPaterno, strApellidoMaterno, strDNI, _
        intIDProfesion, intIDEstadoCivil, intIDCargo, intIDArea, _
        intIDSubArea, strDireccion, strEmail1, strEmail2, strWeb, _
        Format(strFechaNacimiento, "dd/MM/yyyy"), bytActivo, strUsuario, _
        strClave, Format(strFechaExpiracion, "dd/MM/yyyy"), intIDContrato, bytSexo)
        
        
        objConexion.EjecutarConectados
        objConexion.CmConectado.CommandText = strSql
        objConexion.CmConectado.Execute
        
        objFunciones.Espera (0.1)
        
        objConexion.CmConectado.CommandText = "SELECT SCOPE_IDENTITY() AS CODIGO"
        Set RsCodigo = objConexion.CmConectado.Execute
        
        
        If RsCodigo.RecordCount <> 0 Then
            intCodigo = 0 & RsCodigo!Codigo
        End If
        Set RsCodigo = Nothing
        Actualiza = intCodigo
        
    ElseIf bytOpcion = 2 Then
        
        strSql = "Update Personal Set nombre = '?', apellidop = '?', " & _
        "apellidom = '?', dni = '?', idprofesion = ?, idestadocivil = ?, idcargo = ?, " & _
        "idarea = ?, idsubarea = ?, direccion = '?', email1 = '?', email2 = '?', web = '?', " & _
        "fechanacimiento = ?, activo = '?', usuario = '?', clave = '?', " & _
        "fechaexpiracion = ?, idcontrato = ?, sexo = '?' Where codigo = ?"
        
        Actualiza = objConexion.Actualizacion( _
        objFunciones.Prm(strSql, strNombre, strApellidoPaterno, strApellidoMaterno, strDNI, _
        intIDProfesion, intIDEstadoCivil, intIDCargo, intIDArea, intIDSubArea, strDireccion, _
        strEmail1, strEmail2, strWeb, strFechaNacimiento, bytActivo, strUsuario, strClave, _
        strFechaExpiracion, intIDContrato, bytSexo, intCodigo))
        
    End If
    
    Set objConexion = Nothing
    
    ActualizaTelefono intCodigo, RsTelefono
    InsertarImagen intCodigo, objFoto
    
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Actualiza"
  
    
    
End Function


Private Sub ActualizaTelefono(intCodigo As Integer, RsTelefono As ADODB.Recordset)
    On Error GoTo ControlErrores
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Dim intCodigo_ As Integer, intIDTipo_ As Integer, intIDPais_ As Integer, intIDArea_ As Integer
    Dim strTelefono_ As String, strAnexo_ As String, I As Integer
    
    If RsTelefono.RecordCount <> 0 Then
        RsTelefono.MoveFirst
        For I = 0 To RsTelefono.RecordCount - 1
            If RsTelefono("accion") = "3" Then
                intCodigo_ = 0 & RsTelefono!Codigo
                objConexion.Actualizacion ("Delete * From Telefono Where codigo  = " & intCodigo_)
            ElseIf RsTelefono("accion") = "1" Then
                
                intIDTipo_ = 0 & RsTelefono!IDTipo
                intIDPais_ = 0 & RsTelefono!idpais
                intIDArea_ = 0 & RsTelefono!IDArea
                strTelefono_ = "" & RsTelefono!Telefono
                strAnexo_ = "" & RsTelefono!anexo
                
                strSql = "Insert Into Telefono (idpersonal?, idtipo?, idpais?, idarea?, " & _
                "telefono'?', anexo'?' )"
                
                objConexion.Actualizacion ( _
                objFunciones.Prm( _
                strSql, intCodigo, intIDTipo_, intIDPais_, intIDArea_, strTelefono_, strAnexo_))
                
            End If
            RsTelefono.MoveNext
        Next I
    End If
    Set objConexion = Nothing
    Set RsTelefono = Nothing
    Exit Sub
ControlErrores:
    MostrarError Err, strModulo, "ActualizaTelefono"
    Set objConexion = Nothing
    Set RsTelefono = Nothing

End Sub


'Private Function Repetido(RsTelefono As ADODB.Recordset) As Boolean
'    On Error GoTo ControlErrores
'    Dim objConexion As ClsConexion, Rs As New ADODB.Recordset, i As Integer
'    Set objConexion = New ClsConexion
'    Repetido = False
'    If RsTelefono.RecordCount <> 0 Then
'        RsTelefono.MoveFirst
'        For i = 0 To RsTelefono.RecordCount - 1
'
'            Set Rs = objConexion.Consulta("SELECT Personal.empresa As empresa, " & _
'            "Personal.nombre & ' ' & Personal.apellidop  & Personal.apellidom As Persona FROM Telefono " & _
'            "Left Join Personal On Telefono.idpersonal = Personal.codigo WHERE Trim(telefono) = '" & Trim(RsTelefono!Telefono) & "'")
'
'            If Rs.RecordCount <> 0 Then
'                Repetido = True
'                MsgBox ("Este telefono ya existe, pertenece a " & Rs!persona & " - " & Rs!empresa)
'                GoTo 10:
'            End If
'            RsTelefono.MoveNext
'        Next i
'    End If
'10:
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Exit Function
'ControlErrores:
'    MostrarError Err, strModulo, "Repetido"
'    Set objConexion = Nothing
'    Set Rs = Nothing
'    Err.Clear
'    On Error GoTo 0
'End Function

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
        MsgBox ("No existe el registro")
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
    If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
        Dim objConexion  As ClsConexion
        Set objConexion = New ClsConexion
        objConexion.Actualizacion ("Delete From Telefono WHERE idpersonal = " & intCodigo)
        objConexion.Actualizacion ("Delete From Personal WHERE codigo = " & intCodigo)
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
    ByVal strEmail As String, _
    ByVal strUsuario As String, _
    ByVal bytActivo As Byte, _
    ByVal bytSexo As Byte, _
    ByVal strTelefono As String, _
    ByVal intIDContrato As Integer) As String
    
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
    
    If intIDContrato <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idcontrato = " & intIDContrato & ") "
    End If
    
    If intIDEstadoCivil <> 0 Then
        strCriterio = strCriterio & " AND (Personal.idestadocivil = " & intIDEstadoCivil & ") "
    End If
    
    If strNombre <> "" Then
        strCriterio = strCriterio & " AND Personal.nombre LIKE '%" & UCase(strNombre) & "%' "
    End If
    
    If bytActivo < 2 Then
        strCriterio = strCriterio & " AND Personal.activo = '" & bytActivo & "' "
    End If
    
    If bytSexo = 1 Then
        strCriterio = strCriterio & " AND Personal.sexo = '1' "
    ElseIf bytSexo = 2 Then
        strCriterio = strCriterio & " AND Personal.sexo = '2' "
    End If
    
    If strApellidoPaterno <> "" Then
        strCriterio = strCriterio & " AND Personal.apellidop LIKE '%" & UCase(strApellidoPaterno) & "%' "
    End If
    
    If strApellidoMaterno <> "" Then
        strCriterio = strCriterio & " AND Personal.apellidom LIKE '%" & UCase(strApellidoMaterno) & "%' "
    End If
    
    If strUsuario <> "" Then
        strCriterio = strCriterio & " AND Personal.usuario LIKE '%" & UCase(strUsuario) & "%' "
    End If
    
    If strEmail <> "" Then
        strCriterio = strCriterio & " AND (Personal.email1 LIKE '%" & UCase(strEmail) & "%' OR Personal.email2 Like '%" & UCase(strEmail) & "%') "
    End If
    
    If strTelefono <> "" Then
        strCriterio = strCriterio & " AND Telefono.telefono LIKE '%" & strTelefono & "%' "
    End If
    
    Criterio = strCriterio
    
End Function

Private Function Repetido(strUsuario) As Boolean
    On Error GoTo ControlErrores
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Repetido = False
    strSql = "SELECT Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom As Persona From Personal " & _
    "Where LTrim(RTrim(usuario)) = '" & Trim(strUsuario) & "'"
    Set Rs = objConexion.Consulta(strSql)
    If Rs.RecordCount <> 0 Then
        Repetido = True
        MsgBox ("Este Usuario ya existe, pertenece a " & Rs!persona)
    End If
    
    Set objConexion = Nothing
    
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Repetido"
End Function
