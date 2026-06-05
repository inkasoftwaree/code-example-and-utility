VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsReporte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Const strModulo As String = "Reporte"
Dim strSql As String

Dim objFunciones As ClsFunciones

Public Sub Cargo()
    
    strSql = "SELECT 'EXPEDIENTE ' + TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + CONVERT(char(4),Expediente.año, 21) AS expediente, " & _
    "TipoMateria.nombre AS materia, Expediente.fechaingreso AS fechaingresoexpediente, Ubigeo.ubigeo AS ubigeo, " & _
    "Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito as Distrito, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN 'ESCRITO ' + REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "TipoDocumento.nombre + ' ' + Documento.numero AS documento,  " & _
    "Documento.recurrente AS recurrente, Documento.direccion AS direccion, 'D.N.I. ' + Documento.le AS le, Documento.cargo AS cargo, " & _
    "Documento.asunto AS asunto, Documento.folios AS folios, Documento.recepcion AS recepcion, " & _
    "'FECHA ENVIO             : ' + CONVERT(nvarchar(20),Documento.fechaenvio) AS fechaenvio, " & _
    "'FECHA INGRESO           : ' + CONVERT(nvarchar(20),Documento.fechaingreso) AS fechaingresoescrito, " & _
    "'RESPONSABLE DEL INGRESO : ' + Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS personal, " & _
    "Documento.idarea AS idarea, TipoArea.nombre AS area, TipoExpediente.nombre AS tipoexpediente " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN Personal ON Documento.ingreso = Personal.codigo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "LEFT JOIN TipoArea ON Expediente.idarearecepcion = TipoArea.codigo " & _
    "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "WHERE Documento.codigo <> 0 AND Documento.idestadoescrito = 0 " & _
    "AND NOT Documento.fechaenvio IS NULL AND Documento.idtiene = " & TUsuario.Codigo & _
    " ORDER BY Expediente.año, Expediente.expediente "
    
    strSql = "SHAPE (SHAPE {" & strSql & "} AS ESCRITO " & _
    "COMPUTE ESCRITO BY 'expediente', 'materia', 'fechaingresoexpediente', 'ubigeo', 'region', " & _
    "'provincia', 'distrito', 'tipoexpediente') AS EXPEDIENTE " & _
    "COMPUTE EXPEDIENTE BY 'tipoexpediente' "
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset, rptCargo As rptCargo
    Set Rs = New ADODB.Recordset
    Set objConexion = New ClsConexion
    Set rptCargo = New rptCargo
    Set Rs = objConexion.Consulta(strSql)
    
    Set rptCargo.DataSource = Rs
    
    rptCargo.Sections("sección6").Controls("TxtArea").DataField = "tipoexpediente"
    
    rptCargo.Sections("sección8").Controls("TxtExpediente").DataMember = "EXPEDIENTE"
    rptCargo.Sections("sección8").Controls("TxtExpediente").DataField = "expediente"
    rptCargo.Sections("sección8").Controls("TxtMateria").DataMember = "EXPEDIENTE"
    rptCargo.Sections("sección8").Controls("TxtMateria").DataField = "materia"
    
    rptCargo.Sections("sección8").Controls("TxtUbigeo").DataMember = "EXPEDIENTE"
    rptCargo.Sections("sección8").Controls("TxtUbigeo").DataField = "ubigeo"
    rptCargo.Sections("sección8").Controls("TxtRegion").DataMember = "EXPEDIENTE"
    rptCargo.Sections("sección8").Controls("TxtRegion").DataField = "region"
    rptCargo.Sections("sección8").Controls("TxtProvincia").DataMember = "EXPEDIENTE"
    rptCargo.Sections("sección8").Controls("TxtProvincia").DataField = "provincia"
    rptCargo.Sections("sección8").Controls("TxtDistrito").DataMember = "EXPEDIENTE"
    rptCargo.Sections("sección8").Controls("TxtDistrito").DataField = "distrito"
    
    rptCargo.Sections("sección1").Controls("TxtEscrito").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtEscrito").DataField = "escrito"
    
    rptCargo.Sections("sección1").Controls("txtDocumento").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("txtDocumento").DataField = "documento"
    
    rptCargo.Sections("sección1").Controls("TxtRecurrente").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtRecurrente").DataField = "recurrente"
    
    rptCargo.Sections("sección1").Controls("TxtLE").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtLE").DataField = "le"
    rptCargo.Sections("sección1").Controls("TxtCargo").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtCargo").DataField = "cargo"
    rptCargo.Sections("sección1").Controls("TxtAsunto").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtAsunto").DataField = "asunto"
    rptCargo.Sections("sección1").Controls("TxtUsuario").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtUsuario").DataField = "personal"
    rptCargo.Sections("sección1").Controls("TxtFolios").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtFolios").DataField = "folios"
    rptCargo.Sections("sección1").Controls("TxtFechaIngreso").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtFechaIngreso").DataField = "fechaingresoescrito"
    rptCargo.Sections("sección1").Controls("TxtFechaEnvio").DataMember = "ESCRITO"
    rptCargo.Sections("sección1").Controls("TxtFechaEnvio").DataField = "fechaenvio"
    
    
    On Error Resume Next
    Call VerReporte(rptCargo, " ")
    On Error GoTo 0
    
End Sub

Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

'Private Sub CmdExcel_Click()
'  If PBusca = False Then Exit Sub
'
'  If OptConsulta(0).Value = True Then
'     sSql = "SELECT Expediente.fechaingreso AS FECHA_INGRESO, CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.detalle + '-' + REPLICATE('0', " & _
'     "4 - LEN(Expediente.expediente)) + CONVERT(nvarchar(5), Expediente.expediente) " & _
'     "+ '-' + Expediente.año ELSE TipoExpediente.nombre END AS EXPEDIENTE, Estado.nombre AS ESTADO, " & _
'     "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS RESPONSABLE, " & _
'     "Expediente.informe AS INFORME, Expediente.acuerdo AS ACUERDO, Expediente.observacion AS OBSERVACIÓN " & _
'     "FROM Expediente LEFT JOIN " & _
'     "TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo LEFT JOIN " & _
'     "Estado ON Expediente.idestado = Estado.codigo LEFT JOIN " & _
'     "Personal ON Expediente.idresponsable = Personal.codigo " & _
'     "Where EXPEDIENTE.CODIGO <> 0 ? " & _
'     "GROUP BY Expediente.fechaingreso, TIpoExpediente.expediente, TIpoExpediente.nombre, TIpoExpediente.detalle, expediente.año, Expediente.expediente, Expediente.informe, Expediente.acuerdo, Expediente.observacion, " & _
'     "Estado.NOMBRE , Personal.NOMBRE, Personal.APELLIDOP, Personal.APELLIDOM  " & _
'     "ORDER BY Expediente.fechaingreso"
'    ElseIf OptConsulta(1).Value = True Then
'     sSql = "SELECT TipoMateria.nombre AS MATERIA, COUNT(Expediente.codigo) AS CANTIDAD " & _
'     "FROM Expediente LEFT OUTER JOIN " & _
'     "Estado ON Expediente.idestado = dbo.Estado.codigo LEFT OUTER JOIN " & _
'     "TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
'     "Where EXPEDIENTE.CODIGO <> 0 ? " & _
'     "GROUP BY TipoMateria.nombre ORDER BY TipoMateria.nombre"
'    ElseIf OptConsulta(2).Value = True Then
'     sSql = "SELECT TipoMateria.nombre AS materia, dbo.Estado.nombre AS ESTADO, COUNT(dbo.Expediente.codigo) AS CANTIDAD " & _
'     "FROM Expediente LEFT OUTER JOIN " & _
'     "Estado ON dbo.Expediente.idestado = dbo.Estado.codigo LEFT OUTER JOIN " & _
'     "TipoMateria ON dbo.Expediente.idmateria = dbo.TipoMateria.codigo " & _
'     "Where (dbo.EXPEDIENTE.CODIGO <> 0) ? " & _
'     "GROUP BY dbo.TipoMateria.nombre, dbo.Estado.nombre " & _
'     "ORDER BY dbo.TipoMateria.nombre"
'    ElseIf OptConsulta(3).Value = True Then
'     sSql = "SELECT Procedencia.nombre AS procedencia, TipoExpediente.nombre AS tipoexpediente," & _
'     "TipoExpediente.expediente AS expedienteoculto, REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT(nvarchar(5), Expediente.expediente) AS Expediente, " & _
'     "Ubigeo.region AS Region, Ubigeo.provincia AS Provincia, Ubigeo.distrito AS Distrito, Expediente.año AS año, " & _
'     "REPLICATE('0',3 - LEN(Documento.escritonumero)) + CONVERT(nvarchar(5), Documento.escritonumero) AS escritonumero, Documento.escritoletra AS escritoletra, " & _
'     "TipoMateria.nombre AS Materia, Documento.direccion AS direccion, TipoDocumento.nombre AS Tipo, Documento.numero AS numero, " & _
'     "Documento.recurrente AS recurrente, Documento.Asunto AS asunto, Documento.folios AS folios, Documento.cargo AS cargo, Documento.le AS le, " & _
'     "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsableescrito, Documento.fechaenvio AS fechaenvio, " & _
'     "Documento.fechaingreso AS fechaingresoescrito, Documento.recepcion AS fecharecepcionescrito, Expediente.recepcion AS recepcionexpediente, " & _
'     "CASE WHEN Documento.idestadoescrito <= 0 THEN 'NUEVO' ELSE Estado.nombre END AS estadoescrito, " & _
'     "Documento.observacion AS observacionescrito " & _
'     "FROM Documento LEFT JOIN " & _
'     "Expediente ON Documento.idexpediente = Expediente.codigo LEFT JOIN " & _
'     "Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo LEFT JOIN " & _
'     "TipoDocumento ON Documento.idtipo = TipoDocumento.codigo LEFT JOIN " & _
'     "TipoMateria ON Expediente.idmateria = TipoMateria.codigo LEFT JOIN " & _
'     "Personal ON Documento.idtiene = Personal.codigo LEFT JOIN " & _
'     "Estado ON Documento.idestadoescrito = Estado.codigo LEFT JOIN " & _
'     "Procedencia ON Expediente.idprocedencia = Procedencia.codigo LEFT JOIN " & _
'     "TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
'     "WHERE     Documento.codigo <> 0 ? " & _
'     "ORDER BY Expediente.año, Tipoexpediente.detalle, Expediente.expediente "
'
'  End If
'
'    sSql = SQLParams(sSql, sCriterioExpediente)
'
'   Dim Conexion As String, LoExcel As Object, Libro As Object
'
'   Set LoExcel = CreateObject("Excel.Application")
'   Set Libro = LoExcel.Workbooks.Add
'
'   Conexion = "ODBC;DRIVER=SQL Server;SERVER=SERVANTIV\DISPENSA" & _
'   ";UID=TD;PWD=TRAMIDOCJNE2003;DATABASE=TD"
'
'   With Libro.ActiveSheet.QueryTables.Add(Connection:=Conexion, _
'        Destination:=Libro.ActiveSheet.Cells(1, 1), SQL:=sSql)
'       .Refresh
'   End With
'
'   LoExcel.Visible = True
'
'   LoExcel.ActiveWorkbook.Activate
'
'End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub

Public Sub Expediente(strCriterioExpediente As String, strCriterioEscrito As String)
    
    Dim sqlExpediente As String, sqlEscrito As String
    
    Dim ResponsableEscrito As String, ResponsableExpediente As String ' Privilegios
    
    ResponsableEscrito = " LEFT JOIN Personal ON Documento.idtiene = Personal.codigo "
    ResponsableExpediente = " LEFT JOIN Personal ON Expediente.idresponsable = Personal.codigo "
    If TPrivilegio.VerDetalles = False Then
        ResponsableEscrito = " LEFT JOIN Personal ON Documento.ingreso = Personal.codigo "
        ResponsableExpediente = " LEFT JOIN Personal ON Expediente.ingreso = Personal.codigo "
    End If
    
    sqlExpediente = "SELECT Expediente.codigo AS Codigo, " & _
    "'EXPEDIENTE ' + CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año    " & _
    "ELSE TipoExpediente.nombre END AS Expediente, Procedencia.nombre AS procedencia, TipoMateria.nombre AS Materia, " & _
    "Ubigeo.region as Region, Ubigeo.provincia as Provincia,  Ubigeo.distrito as Distrito, Ubigeo.ubigeo AS ubigeo, " & _
    "TipoExpediente.nombre AS tipoexpediente, " & _
    "Expediente.observacion AS observacion, Expediente.informe AS informe, " & _
    "Expediente.acuerdo + CHAR(10) AS acuerdo,  " & _
    "'RESPONSABLE DEL EXPEDIENTE     : '  + Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
    "'FECHA INGRESO DEL EXPEDIENTE   : ' + CONVERT (nvarchar(20), Expediente.fechaingreso)  AS fechaingreso, " & _
    "'FECHA RECEPCIÓN DEL EXPEDIENTE : ' + CONVERT (nvarchar(20), Expediente.recepcion)  AS fecharecepcion, " & _
    "'ESTADO DEL EXPEDIENTE          : '  + CASE WHEN Expediente.idestado < 1 THEN 'ESTADO RECIENTES' ELSE Estado.nombre END AS Estado " & _
    "FROM Expediente  " & _
    "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    ResponsableExpediente & _
    "LEFT JOIN Estado ON Expediente.idestado = Estado.codigo " & _
    "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
    "WHERE Expediente.codigo <> 0 " & strCriterioExpediente
    
    'sqlExpediente = SQLParams(sSqlExpediente, sCriterioExpediente)
    
    sqlEscrito = "SELECT Documento.idexpediente AS Codigo, " & _
    "'ESCRITO ' + CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "Documento.direccion AS direccion, " & _
    "TipoDocumento.nombre + ' ' + Documento.numero AS tipodocumento, Documento.recurrente AS recurrente, " & _
    "Documento.Asunto AS asunto, Documento.observacion AS observacion, CONVERT (nvarchar(5), Documento.folios,3) AS folios, " & _
    "Documento.cargo AS cargo, Documento.le AS le,  " & _
    "Documento.fechaenvio AS fechaenvio, " & _
    "TipoArea.nombre AS area, " & _
    "'RESPONSABLE DEL DOCUMENTO   : ' + Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
    "'FECHA INGRESO DEL DOCUMENTO : ' + CONVERT (nvarchar(20), Documento.fechaingreso)  AS fechaingreso, " & _
    "'ESTADO DEL DOCUMENTO        : ' + CASE WHEN Documento.idestado < 1 THEN 'RECIENTES' ELSE Estado.nombre END AS Estado " & _
    "FROM Documento " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "LEFT JOIN TipoArea ON Documento.idarea = TipoArea.codigo " & _
    ResponsableEscrito & _
    "LEFT JOIN Estado ON Documento.idestadoescrito = Estado.codigo  " & _
    "WHERE Documento.idexpediente <> 0  " & strCriterioEscrito & _
    "ORDER BY Documento.escritonumero, Documento.escritoletra "
    'sqlEscrito = SQLParams(sSqlEscrito, sCriterioEscrito)
    
    
    strSql = "SHAPE {" & sqlExpediente & "}AS EXPEDIENTE " & _
    "APPEND ({" & sqlEscrito & "} AS ESCRITO RELATE CODIGO TO CODIGO) "
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    
    Dim rpt As rptExpediente
    Set rpt = New rptExpediente
    
    Set rpt.DataSource = Rs
    
    rpt.Sections("sección6").Controls("TxtExpediente").DataField = "Expediente"
    rpt.Sections("sección6").Controls("TxtUbigeo").DataField = "ubigeo"
    rpt.Sections("sección6").Controls("TxtRegion").DataField = "region"
    rpt.Sections("sección6").Controls("TxtProvincia").DataField = "provincia"
    rpt.Sections("sección6").Controls("TxtDistrito").DataField = "distrito"
    rpt.Sections("sección6").Controls("TxtMateria").DataField = "materia"
    rpt.Sections("sección6").Controls("TxtProcedencia").DataField = "procedencia"
    
    rpt.Sections("sección6").Controls("TxtResponsableExpediente").DataField = "Responsable"
    rpt.Sections("sección6").Controls("TxtFechaIngresoExpediente").DataField = "Fechaingreso"
    rpt.Sections("sección6").Controls("TxtEstadoExpediente").DataField = "estado"
    
    rpt.Sections("sección6").Controls("TxtObservacionExpediente").DataField = "observacion"
    rpt.Sections("sección6").Controls("TxtInforme").DataField = "informe"
    rpt.Sections("sección6").Controls("TxtAcuerdo").DataField = "acuerdo"
    
    rpt.Sections("sección1").Controls("TxtEscrito").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtEscrito").DataField = "escrito"
    
    
    rpt.Sections("sección1").Controls("TxtTipo").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtTipo").DataField = "tipodocumento"
    'rpt.Sections("sección1").Controls("TxtNumero").DataMember = "ESCRITO"
    'rpt.Sections("sección1").Controls("TxtNumero").DataField = "numero"
    
    rpt.Sections("sección1").Controls("TxtRecurrente").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtRecurrente").DataField = "recurrente"
    
    rpt.Sections("sección1").Controls("TxtLE").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtLE").DataField = "le"
    
    rpt.Sections("sección1").Controls("TxtCargo").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtCargo").DataField = "cargo"
    
    rpt.Sections("sección1").Controls("TxtDireccion").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtDireccion").DataField = "direccion"
    
    rpt.Sections("sección1").Controls("TxtAsunto").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtAsunto").DataField = "asunto"
    
    rpt.Sections("sección1").Controls("TxtObservacion").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtObservacion").DataField = "observacion"
    
    rpt.Sections("sección1").Controls("TxtFolios").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtFolios").DataField = "folios"
    
    rpt.Sections("sección1").Controls("TxtResponsable").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtResponsable").DataField = "Responsable"
    
    rpt.Sections("sección1").Controls("txtFechaIngreso").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("txtFechaIngreso").DataField = "Fechaingreso"
    
    rpt.Sections("sección1").Controls("TxtEstadoEscrito").DataMember = "ESCRITO"
    rpt.Sections("sección1").Controls("TxtEstadoEscrito").DataField = "estado"
    
    If TPrivilegio.VerDetalles = False Then
        rpt.Sections("sección6").Controls("TxtResponsableExpediente").Visible = False
        rpt.Sections("sección6").Controls("TxtObservacionExpediente").Visible = False
        rpt.Sections("sección6").Controls("TxtInforme").Visible = False
        rpt.Sections("sección6").Controls("TxtAcuerdo").Visible = False
    End If
        
    On Error Resume Next
    Call VerReporte(rpt, " ")
    On Error GoTo 0
    
End Sub

