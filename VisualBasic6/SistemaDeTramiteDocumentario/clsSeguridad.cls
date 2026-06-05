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
Option Explicit
Private objFunciones As ClsFunciones
Private strSql As String
Public OmitirClave  As Boolean

Public Sub ParametrosUsuario(intCodigo As Integer)
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    
    strSql = "SELECT Personal.idtipoexpediente AS idtipoexpediente, " & _
    "Personal.idestado AS idestado,  " & _
    "Personal.idareaenvio AS idarea, Personal.iddefectosubarea As idsubarea, " & _
    "TipoArea.nombre As subarea " & _
    "From Personal " & _
    "Left Join TipoArea On Personal.iddefectosubarea = TipoArea.codigo " & _
    "Where Personal.codigo = " & intCodigo
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount <> 0 Then
        
        TDefecto.CodigoTipoExpediente = 0 & Rs!IDTIPOEXPEDIENTE
        TDefecto.CodigoEstado = 0 & Rs!IDESTADO
        TDefecto.CodigoArea = 0 & Rs!IDAREA
        TDefecto.CodigoSubArea = 0 & Rs!idsubarea
        TDefecto.NombreSubArea = "" & Rs!SubArea
        
    End If
    
    Set objConexion = Nothing
    Set Rs = Nothing
    
End Sub

Public Sub CreaTabla(Optional bolCrea As Boolean = True)
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    If bolCrea = False Then
        objConexion.Actualizacion ("DROP TABLE #TipoMateria")
        objConexion.Actualizacion ("DROP TABLE #TipoArea")
        objConexion.Actualizacion ("DROP TABLE #Personal")
        objConexion.Actualizacion ("DROP TABLE #Estado")
    End If
    If bolCrea = True Then
        objConexion.Actualizacion ("SELECT codigo, nombre INTO #TipoMateria FROM TipoMateria ")
        objConexion.Actualizacion ("SELECT codigo, nombre, detalle INTO #TipoArea FROM TipoArea ")
        objConexion.Actualizacion ("SELECT codigo, nombre, apellidop, apellidom INTO #Personal FROM Personal")
        objConexion.Actualizacion ("SELECT codigo, nombre  INTO #Estado FROM Estado ")
        
    End If
    Set objConexion = Nothing
End Sub

Public Function Usuario(bolRevisarClave As Boolean, strUsuario As String, strClave As String, _
    Optional bolCambioClave As Boolean = False, _
    Optional strClaveNueva As String, _
    Optional strClaveNuevaConfirma As String) As Boolean
    
    
    Dim objConexion As ClsConexion, intResultado As Integer
    
    Set objConexion = New ClsConexion
    
    Usuario = False
    
    If bolCambioClave = False Then
        
        If Ingreso(strUsuario, strClave, bolRevisarClave) = True Then
            intResultado = objConexion.Actualizacion( _
            objFunciones.Parametros( _
            "UPDATE Personal SET fechaultimoacceso = GETDATE(), numerologeada = numerologeada + 1, ip = '?' " & _
            "WHERE codigo = ? ", TSistema.IP, TUsuario.Codigo _
            ) _
            )
            
            Usuario = True
            
        Else
            
            MsgBox ("Clave y/o Usuario no hallados ó ha vencido, por favor reintente de nuevo")
            
        End If
        
        '****************Cambia Clave*****************************
        
    ElseIf bolCambioClave = True Then
        If strClaveNueva <> "" And (strClaveNuevaConfirma = strClaveNueva) Then
            If Ingreso(strUsuario, strClave, bolRevisarClave) = True Then
                intResultado = objConexion.Actualizacion( _
                objFunciones.Parametros( _
                "UPDATE Personal SET clave = '?' WHERE codigo = ? ", _
                strClaveNueva, TUsuario.Codigo _
                ) _
                )
                
                Usuario = True
                
                MsgBox ("Su Clave fue cambiada con exito")
                
            Else
                
                MsgBox ("Clave o Usuario equivocados, por favor reintente de nuevo")
                
            End If
            
        Else
            
            MsgBox ("Las Claves nuevas deben ser iguales o no deben estar en blanco")
            
            Exit Function
            
        End If
    End If
    
    
End Function

Public Function Ingreso(strUsuario As String, strClave As String, _
    Optional bolRevisarClave As Boolean = True) As Boolean
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = New ADODB.Recordset
    
    Ingreso = False
    
    strSql = "SELECT  Personal.codigo, Area.nombre As area, TipoArea.nombre As subarea, Personal.nombre, Personal.apellidop, Personal.apellidom, " & _
    "Personal.clave, Personal.fechaexpiracion, " & _
    "GETDATE() As fechaactual, Personal.activo, " & _
    "Privilegio.mnuNuevoDocumento, Privilegio.mnuRecepcionDocumentoDelArea, " & _
    "Privilegio.mnuDocumentoAsignado, " & _
    "Privilegio.mnuMantenimiento, Privilegio.mnuConfiguracion, " & _
    "Privilegio.pVerAreas, Privilegio.pVerDetalles, Privilegio.pAdministrador " & _
    "FROM Personal " & _
    "Left Join Privilegio On Personal.idprivilegio = Privilegio.codigo " & _
    "Left Join Area On Personal.idarea = Area.codigo " & _
    "Left Join TipoArea On Personal.idsubarea = TipoArea.codigo " & _
    "WHERE usuario = '" & strUsuario & "'"
    
    
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount <> 0 Then
        
        If bolRevisarClave = True Then
            If UCase(Trim$(Rs!Clave)) <> UCase(Trim$(strClave)) Then
                Ingreso = False
                Exit Function
            End If
        End If
        
        If Not IsNull(Rs!fechaexpiracion) Then
            If Rs!fechaexpiracion < Rs!fechaactual Then
                Ingreso = False
                Exit Function
            End If
        End If
        
        If Not IsNull(Rs!Activo) Then
            If Rs!Activo = False Then
                Ingreso = False
                Exit Function
            End If
        End If
        
        TUsuario.Codigo = 0 & Rs!Codigo
        TUsuario.NombreCompleto = "" & Rs!Nombre & " " & Rs!APELLIDOP & " " & Rs!APELLIDOM
        TUsuario.Area = "" & Rs!Area
        TUsuario.SubArea = "" & Rs!SubArea
        
        ParametrosUsuario TUsuario.Codigo
        
        
        If Rs!MnuNuevoDocumento = "1" Then TPrivilegio.NuevoDocumento = True Else TPrivilegio.NuevoDocumento = False
        If Rs!mnuRecepcionDocumentoDelArea = "1" Then TPrivilegio.RecepcionDocumentosDelArea = True Else TPrivilegio.RecepcionDocumentosDelArea = False
        If Rs!mnuDocumentoAsignado = "1" Then TPrivilegio.DocumentoAsignado = True Else TPrivilegio.DocumentoAsignado = False
        If Rs!mnuMantenimiento = "1" Then TPrivilegio.Mantenimiento = True Else TPrivilegio.Mantenimiento = False
        If Rs!mnuConfiguracion = "1" Then TPrivilegio.Configuracion = True Else TPrivilegio.Configuracion = False

        If Rs!pVerDetalles = "1" Then TPrivilegio.VerDetalles = True Else TPrivilegio.VerDetalles = False
        If Rs!pVerAreas = "1" Then TPrivilegio.VerTodasLasAreas = True Else TPrivilegio.VerTodasLasAreas = False
        If Rs!pAdministrador = "1" Then TPrivilegio.Administrador = True Else TPrivilegio.Administrador = False
        
        Ingreso = True
        
    End If
    
End Function

Public Sub DatoComputador()
    
    Dim Sistema As Collection, objSistema As clsSistema, Rs As ADODB.Recordset
    Set objSistema = New clsSistema
    Dim ObjConexiones As New ClsConexion, intResultado As Integer
    Set Sistema = objSistema.Sistema
    
    TSistema.NombreMaquina = Sistema("Maquina")
    TSistema.NombreUsuarioMaquina = Sistema("Usuario")
    TSistema.IP = objSistema.IP
    TSistema.HostName = objSistema.HostName
    
    Set Rs = ObjConexiones.Consulta("SELECT codigo FROM Maquina WHERE nombre = '" & TSistema.NombreMaquina & "'")
    If Rs.RecordCount <> 0 Then
        TSistema.CodigoNombreMaquina = 0 & Rs!Codigo
    Else
        intResultado = ObjConexiones.Actualizacion("INSERT INTO Maquina (nombre) VALUES ('" & TSistema.NombreMaquina & "')")
        Set Rs = ObjConexiones.Consulta("SELECT codigo FROM Maquina WHERE nombre = '" & TSistema.NombreMaquina & "'")
        If Rs.RecordCount <> 0 Then
            TSistema.CodigoNombreMaquina = 0 & Rs!Codigo
        End If
    End If
    
    Set Rs = ObjConexiones.Consulta("SELECT codigo FROM Usuario WHERE nombre = '" & TSistema.NombreUsuarioMaquina & "'")
    If Rs.RecordCount <> 0 Then
        TSistema.CodigoUsuarioMaquina = 0 & Rs!Codigo
    Else
        intResultado = ObjConexiones.Actualizacion("INSERT INTO Usuario (nombre) VALUES ('" & TSistema.NombreUsuarioMaquina & "')")
        Set Rs = ObjConexiones.Consulta("SELECT codigo FROM Usuario WHERE nombre = '" & TSistema.NombreUsuarioMaquina & "'")
        If Rs.RecordCount <> 0 Then
            TSistema.CodigoUsuarioMaquina = 0 & Rs!Codigo
        End If
    End If
    
End Sub

Private Sub Class_Initialize()
    
    Set objFunciones = New ClsFunciones
    OmitirClave = False
    
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub


'Public Sub ActualizaParametrosaaaaaaaaaaaaaaaaaaaa()
'
'   Dim Rs As ADODB.Recordset, ObjConexiones As New ClsConexion
'   Set Rs = ObjConexiones.Consulta("SELECT * FROM Configuracion WHERE idpersonal = " & Glo.IDPersonal)
'
'   Glo.VerificaClave = False
'   Glo.Ruta = ""
'   Glo.Campos = ""
'
'   If Rs.RecordCount <> 0 Then
'      Glo.VerificaClave = CBool(Rs!Clave)
'      Glo.Ruta = "" & Rs!Ruta
'
'      Glo.Campos = "": Glo.Encabezado = ""
'
'      If Rs!C1 = True Then Glo.Campos = "Dispensas.fechaingreso AS Fecha_ingreso,": Glo.Encabezado = "Fecha,"
'      If Rs!C2 = True Then Glo.Campos = Glo.Campos & "TO_CHAR(Dispensas.resolucion,'0000') || '-' || Dispensas.año || '-SG' AS  Resolucion,": Glo.Encabezado = Glo.Encabezado & "Resolución,"
'      If Rs!C3 = True Then Glo.Campos = Glo.Campos & "Dispensas.nombre As Nombre,": Glo.Encabezado = Glo.Encabezado & "Nombre,"
'      If Rs!C4 = True Then Glo.Campos = Glo.Campos & "Dispensas.apellidop As Apellido_Paterno,": Glo.Encabezado = Glo.Encabezado & " Apellido_Paterno,"
'      If Rs!C5 = True Then Glo.Campos = Glo.Campos & "Dispensas.apellidom As Apellido_Materno,": Glo.Encabezado = Glo.Encabezado & " Apellido_Materno,"
'      If Rs!C6 = True Then Glo.Campos = Glo.Campos & "Dispensas.dni As DNI,": Glo.Encabezado = Glo.Encabezado & "DNI,"
'      If Rs!C7 = True Then Glo.Campos = Glo.Campos & "DECODE(Dispensas.sexo, '1', 'MASCULINO','2','FEMENINO') As Sexo,": Glo.Encabezado = Glo.Encabezado & "Sexo,"
'      If Rs!C8 = True Then Glo.Campos = Glo.Campos & "DECODE(LENGTH(LTRIM(RTRIM(Dispensas.fechanacimiento))), 8, SUBSTR(Dispensas.fechanacimiento, 7, 2) || '/' || SUBSTR(Dispensas.fechanacimiento, 5, 2) || '/' || SUBSTR(Dispensas.fechanacimiento, 1, 4)) As Fecha_Nacimiento,": Glo.Encabezado = Glo.Encabezado & "Fecha_Nacimiento,"
'      If Rs!C9 = True Then Glo.Campos = Glo.Campos & "TipoProceso.nombre || ' ' || Proceso.nombre || ' DEL ' || TO_CHAR(TO_DATE(Proceso.fecha,'dd/mm/yy'),'dd MONTH yyyy') As Elección,": Glo.Encabezado = Glo.Encabezado & "Eleccion,"
'      If Rs!C10 = True Then Glo.Campos = Glo.Campos & "Motivo.nombre AS Motivo,": Glo.Encabezado = Glo.Encabezado & "Mótivo"
'      If Rs!C11 = True Then Glo.Campos = Glo.Campos & "Dispensas.holograma As Holograma,": Glo.Encabezado = Glo.Encabezado & "Holograma,"
'      If Rs!C12 = True Then Glo.Campos = Glo.Campos & "Causa.nombre As Causa,": Glo.Encabezado = Glo.Encabezado & "Causa,"
'      If Rs!C13 = True Then Glo.Campos = Glo.Campos & "Ubigeo.ubigeo As ubigeo,": Glo.Encabezado = Glo.Encabezado & "Ubigeo,"
'      If Rs!C14 = True Then Glo.Campos = Glo.Campos & "Ubigeo.region AS Región,": Glo.Encabezado = Glo.Encabezado & "Región,"
'      If Rs!C15 = True Then Glo.Campos = Glo.Campos & "Ubigeo.provincia AS provincia,": Glo.Encabezado = Glo.Encabezado & "Provincia,"
'      If Rs!C16 = True Then Glo.Campos = Glo.Campos & "Ubigeo.distrito As Distrito,": Glo.Encabezado = Glo.Encabezado & "Distrito,"
'
'      If Trim(Glo.Campos) <> "" Then
'         Glo.Campos = Left(Glo.Campos, Len(Glo.Campos) - 1)
'      End If
'
'      If Trim(Glo.Encabezado) <> "" Then
'         Glo.Encabezado = Left(Glo.Encabezado, Len(Glo.Encabezado) - 1)
'      End If
'
'   End If
'   If Trim(Glo.Campos) = "" Then
'      Glo.Campos = " Dispensas.codigo    As Codigo "
'   End If
'   Rs.Close
'
'
'   Set Rs = ObjConexiones.Consulta("SELECT * FROM Sys_Dispensa")
'   If Rs.RecordCount <> 0 Then
'      TCorreo.Host = "" & Rs!Host
'      TCorreo.CorreoPara = "" & Rs!Correo1
'      TCorreo.NombrePara = "" & Rs!Nombre1
'      TCorreo.CorreoCopiaPara = "" & Rs!Correo2
'      TCorreo.NombreCopiaPara = "" & Rs!Nombre2
'   End If
'   Rs.Close
'   Set ObjConexiones = Nothing
'
'End Sub

Public Sub Ratios()
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta("SELECT nombre, direccion, telefono1, Fax, web, smtp, clave FROM Entidad")
    
    If Rs.RecordCount <> 0 Then
        
        TRatio.NombreEmpresa = "" & Rs!Nombre
        TRatio.Direccion = "Dirección " & Rs!Direccion
        TRatio.Telefono = "Central Telefónica: " & Rs!TELEFONO1 & " - Telefax: " & Rs!fax
        TRatio.Web = "Página Web " & Rs!Web
        TRatio.SMTP = "" & Rs!SMTP
        
        
        If Not IsNull(Rs!Clave) Then
            If Rs!Clave = False Then
                OmitirClave = True
            End If
        End If
        
    End If
    
    Set objConexion = Nothing
    Set Rs = Nothing
    
End Sub

