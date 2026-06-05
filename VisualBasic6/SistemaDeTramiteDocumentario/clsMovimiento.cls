VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMovimiento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private objFunciones As ClsFunciones
Private Const strModulo = "clsMovimiento"
Dim strSql As String

Public Function MuestraCargos(Optional strCriterio As String = "") As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    strSql = "SELECT Documento.codigo AS codigo,  " & _
    "Documento.fechaingreso AS fechaingreso, Documento.fechaenvio AS fechaenvio, " & _
    "CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año  ELSE TipoExpediente.nombre END AS Expediente, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 4 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "TipoMateria.nombre AS materia, TipoArea.nombre AS area,  " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS personal, " & _
    "Documento.idexpediente AS idexpediente, documento.idestado as rr " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN Personal ON Documento.idrecepcion = Personal.codigo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoArea ON Documento.idarea = TipoArea.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "WHERE Documento.idestadoescrito = '0' AND Documento.idtiene = " & TUsuario.Codigo & _
    "Order By Documento.fechaingreso "
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Set MuestraCargos = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "MuestraCargos"
    
End Function


Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub
Public Function MuestraBandeja1(strCriterio As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    'strSql = "SELECT TOP 150 Documento.codigo AS codigo, Documento.fechaenvio AS fechaenvio, " & _
    "CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año " & _
    "ELSE TipoExpediente.sigla + '-' + Procedencia.nombre END AS Expediente, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito," & _
    "TipoMateria.nombre AS materia, TipoDocumento.nombre AS tipo, Documento.numero AS numero, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS personal, " & _
    "Documento.idexpediente AS idexpediente " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo " & _
    "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "WHERE Documento.idarea IS NULL AND Documento.idrecepcion  = " & TUsuario.Codigo & " " & strCriterio & _
    "ORDER BY Documento.fechaenvio DESC"
    
    strSql = "SELECT TOP 150 Documento.codigo AS codigo, Documento.fechaenvio AS fechaenvio, " & _
    "CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año " & _
    "ELSE TipoExpediente.nombre END AS Expediente, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito," & _
    "TipoMateria.nombre AS materia, TipoDocumento.nombre AS tipo, Documento.numero AS numero, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS personal, " & _
    "Documento.idexpediente AS idexpediente " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "WHERE Documento.idarea = " & TDefecto.CodigoArea & " AND Documento.idrecepcion  = " & TUsuario.Codigo & " " & strCriterio & _
    "Order By Documento.fechaenvio DESC"
    
    Set MuestraBandeja1 = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "MuestraBandeja1"
    
End Function

Public Function RecepcionaBandeja1(intCodigo As Integer) As Integer
    
    On Error GoTo ControlErrores
    Dim objConexion As ClsConexion, intResultado As Integer
    Set objConexion = New ClsConexion
    
    strSql = "INSERT INTO Movimiento (iddocumento, idenvio, idareaenvio, fechaenvio, idrecepciona, " & _
    "idarearecepciona, fecharecepcion, idestado, nota) SELECT Documento.codigo, Documento.idtiene, " & _
    "Personal.idarea, Documento.fechaenvio, '?', '?', GETDATE(), Documento.idestadoescrito, " & _
    "Documento.nota FROM Documento " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo " & _
    "WHERE Documento.codigo = ?"
    strSql = objFunciones.Parametros(strSql, TUsuario.Codigo, TDefecto.CodigoArea, intCodigo)
    intResultado = objConexion.Actualizacion(strSql)
    
    
    strSql = "UPDATE Documento SET idarea = NULL, idrecepcion = NULL, fechaenvio = NULL, " & _
    "idtiene = '?', recepcion = GETDATE(), idestadoescrito = idestadotemp, " & _
    "nota = NULL WHERE codigo = ? "
    strSql = objFunciones.Parametros(strSql, TUsuario.Codigo, intCodigo)
    intResultado = objConexion.Actualizacion(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "RecepcionaBandeja1"
    
End Function

Public Function MuestraBandeja2(strCriterioExpediente As String, strCriterioEscrito As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    strSql = "SELECT TOP 350 Documento.idexpediente AS idexpediente, " & _
    "TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año AS Expediente, " & _
    "TipoMateria.nombre AS Materia, " & _
    "Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito as Distrito, " & _
    "Documento.codigo AS idescrito, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "TipoDocumento.nombre + ' ' + Documento.numero AS documento, " & _
    "Documento.recurrente AS recurrente, 'D.N.I. ' + Documento.le AS le, Documento.cargo AS cargo, " & _
    "Documento.fechaingreso AS fechaingresoescrito, Documento.recepcion AS fecharecepcionescrito, " & _
    "Documento.idtiene AS idtiene, Documento.fechaenvio fechaenvioescrito, " & _
    "Documento.fechaingreso AS fechaingresoescrito, " & _
    "Expediente.fechaingreso AS fechaingresoexpediente, Expediente.recepcion AS fecharecepcionexpediente " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente= Expediente.codigo " & _
    "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "WHERE Documento.codigo <> 0  ? ? ORDER BY Documento.idexpediente, " & _
    "Documento.escritonumero, Documento.escritoletra "
    
    'strSql = "SELECT TOP 350 Documento.idexpediente AS idexpediente, TipoExpediente.nombre AS tipoexpediente, " & _
    "TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año AS Expediente, " & _
    "TipoMateria.nombre AS Materia, Ubigeo.ubigeo As ubigeo, Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito as Distrito, " & _
    "Expediente.informe AS informe, Expediente.acuerdo AS acuerdo, Documento.codigo AS idescrito, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "TipoDocumento.nombre + ' ' + Documento.numero AS documento, " & _
    "Documento.recurrente AS recurrente, 'D.N.I. ' + Documento.le AS le, Documento.cargo AS cargo, " & _
    "Documento.fechaingreso AS fechaingresoescrito, Documento.recepcion AS fecharecepcionescrito, " & _
    "Documento.asunto AS asunto, Documento.observacion AS observacion, Documento.folios AS folio, " & _
    "Documento.idtiene AS idtiene, Documento.fechaenvio fechaenvioescrito, " & _
    "Documento.fechaingreso AS fechaingresoescrito, " & _
    "CASE WHEN Expediente.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estadoexpediente, " & _
    "Expediente.fechaingreso AS fechaingresoexpediente, Expediente.recepcion AS fecharecepcionexpediente, " & _
    "TipoExpediente.expediente As varios  " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente= Expediente.codigo " & _
    "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "LEFT JOIN Estado ON Expediente.idestado = Estado.codigo " & _
    "WHERE Documento.codigo <> 0  ? ? ORDER BY Documento.idexpediente, " & _
    "Documento.escritonumero, Documento.escritoletra "
    
    '  ResponsableEscrito = " LEFT JOIN Personal ON Documento.ingreso = Personal.codigo "
    '  ResponsableExpediente = " LEFT JOIN Personal ON Expediente.ingreso = Personal.codigo "
    '
    '  sqlExpediente = "SELECT Expediente.codigo AS Codigo, " & _
    '  "'FECHA INGRESO                       ' + CONVERT (nvarchar(20), Expediente.fechaingreso)  AS fechaingreso, " & _
    '  "CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año    " & _
    '  "ELSE TipoExpediente.nombre END AS Expediente, Procedencia.nombre AS procedencia, TipoMateria.nombre AS Materia, " & _
    '  "'REGIÓN ' + Ubigeo.region as Region, 'PROVINCIA ' + Ubigeo.provincia as Provincia, 'DISTRITO ' + Ubigeo.distrito as Distrito, 'UBIGEO ' + Ubigeo.ubigeo AS ubigeo, " & _
    '  "'RESPONSABLE EXPEDIENTE   ' + Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
    '  "'FECHA RECEPCIÓN                  ' + CONVERT (nvarchar(20), Expediente.recepcion)  AS fecharecepcion, " & _
    '  "TipoExpediente.nombre AS tipoexpediente, " & _
    '  "CASE WHEN Expediente.idestado < 1 THEN 'ESTADO RECIENTES' ELSE 'ESTADO ' + Estado.nombre END AS Estado, " & _
    '  "'OBSERVACION' + CHAR(10) + Expediente.observacion AS observacion,'INFORME' + CHAR(10) + Expediente.informe AS informe, " & _
    '  "'ACUERDO' + CHAR(10) + Expediente.acuerdo AS acuerdo  " & _
    '  "FROM Expediente  " & _
    '  "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    '  "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    '  "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    '  ResponsableExpediente & _
    '  "LEFT JOIN Estado ON Expediente.idestado = Estado.codigo " & _
    '  "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
    '  "WHERE Expediente.codigo <>  0 " ' & intCodigo
    '  'sqlExpediente = SQLParams(sSqlExpediente, sCriterioExpediente)
    '
    '  sqlEscrito = "SELECT Documento.idexpediente AS Codigo, " & _
    '  "'FECHA INGRESO ' + CONVERT (nvarchar(20), Documento.fechaingreso)  AS fechaingreso, " & _
    '  "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    '  "Documento.direccion AS direccion, " & _
    '  "TipoDocumento.nombre AS Tipo, Documento.numero AS numero, Documento.recurrente AS recurrente, " & _
    '  "Documento.Asunto AS asunto, 'OBSERVACION' + CHAR(10) + Documento.observacion AS observacion,'FOLIOS ' + CONVERT (nvarchar(3), Documento.folios,3) AS folios, " & _
    '  "Documento.cargo AS cargo, Documento.le AS le,  " & _
    '  "'RESPONSABLE ' + Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
    '  "Documento.fechaenvio AS fechaenvio, " & _
    '  "CASE WHEN Documento.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado, " & _
    '  "TipoArea.nombre AS area, " & _
    '  "'FECHA RECEPCIÓN ' + CONVERT (nvarchar(15), Documento.recepcion,3)  AS fecharecepcion  " & _
    '  "FROM Documento " & _
    '  "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    '  "LEFT JOIN TipoArea ON Documento.idarea = TipoArea.codigo " & _
    '  ResponsableEscrito & _
    '  "LEFT JOIN Estado ON Documento.idestadoescrito = Estado.codigo  " & _
    '  "WHERE Documento.codigo <> 0  " & _
    '  "ORDER BY Documento.idexpediente "
    '
    '       strSql = "SHAPE {" & sqlExpediente & "}AS EXPEDIENTE " & _
    '  "APPEND ({" & sqlEscrito & "} AS ESCRITO RELATE CODIGO TO CODIGO) "
    
    strSql = objFunciones.Parametros(strSql, strCriterioEscrito, strCriterioExpediente)
    
    Set MuestraBandeja2 = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "MuestraBandeja2"
End Function

Public Function MuestraSecretaria(strCriterio As String) As ADODB.Recordset
    On Error GoTo ControlErrores
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    strSql = "SELECT Documento.codigo AS codigo, Documento.fechaingreso AS fechaingreso, " & _
    "Documento.fechaenvio AS fechaenvio, TipoExpediente.sigla AS tipoexpediente, " & _
    "CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año    " & _
    "ELSE TipoExpediente.sigla + '-' + Procedencia.nombre END AS Expediente, " & _
    "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
    "Documento.escritoletra AS escritoletra, TipoMateria.nombre AS materia, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS personal, " & _
    "Documento.idexpediente AS idexpediente " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "WHERE Documento.idarea = ? AND Documento.idrecepcion IS NULL  " & _
    "ORDER BY Documento.fechaenvio DESC"
    
    strSql = objFunciones.Parametros(strSql, TDefecto.CodigoArea, strCriterio)
    
    Set MuestraSecretaria = objConexion.Consulta(strSql)
    Set objConexion = Nothing
    Exit Function
    
ControlErrores:

    Set objConexion = Nothing
    MostrarError Err, strModulo, "MuestraSecretaria"
    
End Function

Public Function RecepcionaSecretaria(intCodigo As Integer) As Integer
    
    On Error GoTo ControlErrores
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    strSql = "INSERT INTO Movimiento (iddocumento, idenvio, idareaenvio, fechaenvio, idrecepciona, " & _
    "idarearecepciona, fecharecepcion, idestado, nota) SELECT Documento.codigo, Documento.idtiene, " & _
    "Personal.idarea, Documento.fechaenvio, '?', '?', GETDATE(), Documento.idestadoescrito, " & _
    "Documento.nota FROM Documento " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo WHERE Documento.codigo = ?"
    strSql = objFunciones.Parametros(strSql, TUsuario.Codigo, TDefecto.CodigoArea, intCodigo)
    objConexion.Actualizacion (strSql)
    
    strSql = "UPDATE Documento SET idarea = NULL, idrecepcion = NULL, fechaenvio = NULL, " & _
    "idtiene = '?', recepcion = GETDATE(), idestadoescrito = idestadotemp, nota = NULL WHERE codigo = ? "
    strSql = objFunciones.Parametros(strSql, TUsuario.Codigo, intCodigo)
    objConexion.Actualizacion (strSql)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "RecepcionaSecretaria"
    
End Function

Public Function EnviaDocumento(intIDArea As Integer, intIDRecepcion As Integer, _
    intIDEstado As Integer, strNota As String, intCodigo As Integer) As Integer
    On Error GoTo ControlErrores
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Dim strArea As String, strRecepcion As String, strEstado As String, strFecha As String
    
    If intIDArea = 0 Then
        MsgBox ("Po favor Ingreso Area")
        Exit Function
    End If
    
    If intIDEstado = 0 Then
        MsgBox ("Po favor Ingreso Estado")
        Exit Function
    End If
    
    EnviaDocumento = 0
    
    strSql = "UPDATE Documento SET idarea = ?, idrecepcion = ?, fechaenvio = GETDATE(), " & _
    "idestadotemp = ?, nota = '?' WHERE codigo = ? "
    
    strSql = objFunciones.Parametros(strSql, intIDArea, intIDRecepcion, intIDEstado, _
    strNota, intCodigo)
    
    EnviaDocumento = objConexion.Actualizacion(strSql)
    
   
    Set objConexion = Nothing
    
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "EnviaDocumento"
End Function

Public Function AnulaEnviaDocumento(intCodigo As Integer) As Integer
    On Error GoTo ControlErrores
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    strSql = "UPDATE Documento SET idarea = NULL, idrecepcion = NULL, fechaenvio = NULL, " & _
    "idestadotemp = NULL WHERE codigo = ? "
    
    strSql = objFunciones.Parametros(strSql, intCodigo)
    AnulaEnviaDocumento = objConexion.Actualizacion(strSql)
    
    Set objConexion = Nothing
    
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "AnulaEnviaDocumento"
End Function

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub

'Public Sub EnviaExpediente(intIDArea As Integer, intIDRecepcion As Integer, intIDEstado As Integer, _
'                           intCodigo As Integer)
'
'    On Error GoTo ControlErrores
'
'       Dim objConexion As ClsConexion, intResultado As Integer
'       Set objConexion = New ClsConexion
'
'       Dim strArea As String, strRecepcion As String, strEstado As String, strFecha As String
'
'       If intIDArea = 0 And intIDRecepcion = 0 And intIDEstado = 0 And Trim$(strNota) = "" Then
'          strFecha = " NULL "
'         Else
'           strFecha = " GETDATE() "
'       End If
'
'       If intIDArea = 0 Then
'          strArea = " NULL "
'         ElseIf intIDArea > 0 Then
'          strArea = intIDArea
'       End If
'
'       If intIDRecepcion = 0 Then
'          strRecepcion = " NULL "
'         ElseIf intIDRecepcion > 0 Then
'          strRecepcion = intIDRecepcion
'       End If
'
'       If intIDEstado = 0 Then
'          strEstado = " NULL "
'         ElseIf intIDEstado > 0 Then
'          strEstado = intIDEstado
'       End If
'
'
'  TConsulta.Pin = False
'  TConsulta.Nombre = "Area"
'  Me.Visible = False
'  FrmBuscaTipo.Show vbModal
'  If TConsulta.Pin = True Then
'     LblIDArea.Caption = TConsulta.ID
'     lblArea.Caption = TConsulta.Nombre
'     lblArea.ToolTipText = TConsulta.Nombre
'     LblIDEstado.Caption = Glo.IDESTADODEFAULT
'     lblEstado.Caption = Glo.ESTADODEFAULT
'     LblIDEnvio.Caption = ""
'     LblEnvio.Caption = ""
'
'     'Areea
'     sSql = "UPDATE Documento SET idarea = '?', idrecepcion = NULL, fechaenvio = GETDATE(), " & _
'     "idestadotemp = '?' WHERE idexpediente = ? AND idtiene = ?"
'     PEjecuta SQLParams(sSql, TConsulta.ID, Glo.IDESTADODEFAULT, Val(Trim(LblCodigoExpediente.Caption)), _
'     Glo.IDUSUARIO)
'
'     'respnsble
'     sSql = "UPDATE Documento SET idarea = NULL, idrecepcion = '?', fechaenvio = GETDATE(), " & _
'     "idestadotemp = '?' WHERE idexpediente = '?' AND idtiene = '?' "
'
'     'Estado
'     sSql = "UPDATE Documento SET idestadotemp = '?' WHERE idexpediente = '?' AND idtiene = '?'"
'     PEjecuta SQLParams(sSql, TConsulta.ID, Val(Trim(LblCodigoExpediente.Caption)), Glo.IDUSUARIO)
'
'  End If
'  frmExpediente.Show vbModal
'
'End Sub

