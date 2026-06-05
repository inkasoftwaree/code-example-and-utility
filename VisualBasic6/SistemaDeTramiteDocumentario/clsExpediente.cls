VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsExpediente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo As String = "clsExpediente"
Private objFunciones As ClsFunciones, strSql As String

Public Function Muestra(intCodigo As Integer) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    strSql = "SELECT Expediente.codigo AS Codigo, TipoExpediente.expediente As Dato1, " & _
    "CASE WHEN TipoExpediente.expediente = '1' THEN " & _
    "TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año    " & _
    "ELSE TipoExpediente.nombre END AS Expediente, " & _
    "Expediente.idprocedencia AS idprocedencia, Expediente.idmateria AS idmateria, " & _
    "Expediente.idsubmateria As idsubmateria, " & _
    "Expediente.fechaingreso AS fechaingreso, Expediente.fechaedicion AS fechaedicion, Expediente.fechaenvio AS fechaenvio, " & _
    "Expediente.recepcion AS recepcionexpediente, Expediente.idresponsable As idresponsable, " & _
    "Expediente.idestado AS Estado, Expediente.Ubigeo As ubigeo, " & _
    "Expediente.idtiene AS idtiene, Expediente.idestado AS idestado,  " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS ResponsableIngreso, " & _
    "Expediente.informe AS informe, Expediente.acuerdo AS acuerdo, Expediente.observacion AS observacion " & _
    "FROM Expediente " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "LEFT JOIN Personal ON Expediente.ingreso = Personal.codigo " & _
    "WHERE Expediente.codigo = " & intCodigo
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Set Muestra = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
    
ControlErrores:
    
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Muestra"
    
End Function
'Public Function MuestraGenerados(intIDExpediente As Integer) As ADODB.Recordset
'
'    On Error GoTo ControlErrores
'
'    strSQL = "SELECT Generados.codigo, Generados.idtipo, Generados.idexpediente, " & _
'    "Generados.detalle, Generados.fecha, TipoDocGenerado.nombre As Tipo, Generados.numero " & _
'    "FROM Generados " & _
'    "LEFT JOIN TipoDocGenerado ON Generados.idtipo = TipoDocGenerado.codigo " & _
'    "WHERE Generados.idexpediente = " & intIDExpediente
'
'    Dim objConexion As ClsConexion
'    Set objConexion = New ClsConexion
'
'    Set MuestraGenerados = objConexion.Consulta(strSQL)
'    Set objConexion = Nothing
'    Exit Function
'
'ControlErrores:
'
'    Set objConexion = Nothing
'    MostrarError Err, strModulo, "MuestraGenerados"
'
'End Function


Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub
'Public Function Escrito(intCodigo As Integer, strCriterio As String) As ADODB.Recordset
'    On Error GoTo ControlErrores
'
'    strSQL = "SELECT Documento.codigo AS Codigo, " & _
'    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
'    "TipoDocumento.nombre AS tipo, Documento.numero As numero, " & _
'    "Documento.recurrente AS recurrente, Documento.cargo As cargo, " & _
'    "Documento.fechaingreso AS fechaingreso, " & _
'    "Estado.nombre AS estado, " & _
'    "Documento.idtiene AS idtiene, Documento.observacion " & _
'    "FROM Documento  " & _
'    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
'    "LEFT JOIN Estado ON Documento.idestado = Estado.codigo " & _
'    "WHERE Documento.idexpediente = '?' ? ORDER BY Documento.escritonumero DESC, " & _
'    "Documento.escritoletra DESC"
'
'    strSQL = objFunciones.Parametros(strSQL, intCodigo, strCriterio)
'
'    Dim objConexion As ClsConexion
'    Set objConexion = New ClsConexion
'
'    Set Escrito = objConexion.Consulta(strSQL)
'
'    Set objConexion = Nothing
'    Exit Function
'ControlErrores:
'    Set objConexion = Nothing
'    MostrarError Err, strModulo, "Escrito"
'End Function

Public Function Edita(intIDProcedencia As Integer, _
    intIDMateria As Integer, intIDSubMateria As Integer, _
    strUbigeo As String, intCodigo As Integer) As Integer
    
    On Error GoTo ControlErrores
    
    strSql = "UPDATE Expediente SET fechaedicion = GETDATE(), edicion = '?',  " & _
    "idprocedencia = '?', idmateria = '?', idsubmateria = '?', ubigeo = '?' " & _
    "WHERE codigo = '?' "
    
    strSql = objFunciones.Parametros(strSql, TUsuario.Codigo, _
    intIDProcedencia, intIDMateria, intIDSubMateria, strUbigeo, intCodigo)
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Edita = objConexion.Actualizacion(strSql)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Edita"
    
End Function

Public Function ActualizaObservacionEscritos(intCodigo As Integer, strObservacion As String) As Integer
    
    On Error GoTo ControlErrores
    strSql = "UPDATE Documento SET Observacion = '?' WHERE codigo = '?' "
    strSql = objFunciones.Prm(strSql, strObservacion, intCodigo)
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    ActualizaObservacionEscritos = objConexion.Actualizacion(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "ActualizaObservacionEscritos"
    
End Function

Public Function ActualizaObservacionExpediente(intCodigo As Integer, strInforme As String, _
    strAcuerdo As String, strObservacion As String) As Integer
    On Error GoTo ControlErrores
    strSql = "UPDATE Expediente SET informe = '?', acuerdo = '?', observacion = '?' WHERE codigo = '?' "
    strSql = objFunciones.Prm(strSql, strInforme, strAcuerdo, strObservacion, intCodigo)
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    ActualizaObservacionExpediente = objConexion.Actualizacion(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "ActualizaObservacionExpediente"
End Function

Public Function ActualizaResponsable(intCodigo As Integer, intIDResponsable As Integer) As Integer
    On Error GoTo ControlErrores
    strSql = objFunciones.Parametros("UPDATE Expediente SET idresponsable = '?'  WHERE codigo = '?' ", _
    intIDResponsable, intCodigo)
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    ActualizaResponsable = objConexion.Actualizacion(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "ActualizaResponsable"
End Function

Public Function ActualizaEstado(intCodigo As Integer, intIDEstado As Integer) As Integer
    On Error GoTo ControlErrores
    strSql = objFunciones.Prm("UPDATE Expediente SET idestado = '?'  WHERE codigo = '?' ", _
    intIDEstado, intCodigo)
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    ActualizaEstado = objConexion.Actualizacion(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "ActualizaEstado"
End Function

Public Function SiguienteExpediente(intIDTipoExpediente As Integer, strAno As String) As Integer

    On Error GoTo ControlErrores
    strSql = "Select Max(Expediente) As siguiente From Expediente Where idtipo = ? And Año = '?' "
    strSql = objFunciones.Parametros(strSql, intIDTipoExpediente, strAno)
    
    Dim objConexion As ClsConexion, intUltimo As Integer, Rs As ADODB.Recordset
    
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount <> 0 Then
        If Not IsNull(Rs!siguiente) Then
            SiguienteExpediente = 0 & Rs!siguiente
        Else
            SiguienteExpediente = 1
        End If
    Else
        SiguienteExpediente = 1
    End If
    Set objConexion = Nothing
    Set Rs = Nothing
    Exit Function
    
ControlErrores:

    Set objConexion = Nothing
    MostrarError Err, strModulo, "SiguienteExpediente"
    
End Function

