VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsReporte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ObjFunciones As ClsFunciones
Private strSQL As String


Public Sub ReporteExcel(Optional strCriterio As String = "")
    
    If Trim(tDefecto.Campos) = "" Then MsgBox ("Ingrese campos"): Exit Sub
    
    strSQL = "SELECT " & tDefecto.Campos & " FROM Expediente " & _
    "Left Join UbigeoP Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Materia  ON Expediente.idmateria = Materia.codigo " & _
    "Left Join Fiscalia  ON Expediente.idfiscalia = Fiscalia.codigo " & _
    "Left Join Juzgado  ON Expediente.idjuzgado = Juzgado.codigo " & _
    "Left Join Sala  ON Expediente.idsala = Sala.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Expediente.idestado = Estado.codigo " & _
    "WHERE Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & " " & strCriterio
    
    Dim objConexion As ClsConexion, Rs As New ADODB.Recordset
    Set objConexion = New ClsConexion
    
    Set Rs = objConexion.Consulta(strSQL)
    
    objConexion.ExcelRecordset Rs
    
End Sub


Public Sub Reporte(strCriterio As String)

    strSQL = "SELECT Tipo.nombre AS tipo, " & _
    "TO_CHAR(Expediente.legajo,'0000') || '-' || Expediente.año AS legajo, " & _
    "Expediente.Expediente AS Expediente, Naturaleza.nombre as Naturaleza, Proceso.nombre AS proceso, " & _
    "Materia.nombre as Materia, Expediente.demandante AS demandante, " & _
    "Expediente.demandado AS demandado, Expediente.partecivil AS partecivil,  " & _
    "Juzgado.nombre as Juzgado, Fiscalia.nombre as Fiscalia, Sala.nombre as Sala, Institucion.nombre As institucion, Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
    "Expediente.detalle AS detalle, Estado.nombre as Estado, Expediente.monto AS monto, " & _
    "substr(Expediente.fe_inicio,7,2)||'/'||substr(Expediente.fe_inicio,5,2)||'/'||substr(Expediente.fe_inicio,1,4) AS fechainicio," & _
    "substr(Expediente.fe_final,7,2)||'/'||substr(Expediente.fe_final,5,2)||'/'||substr(Expediente.fe_final,1,4) AS fechafinal " & _
    "From Expediente " & _
    "Left Join UbigeoP Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Materia  ON Expediente.idmateria = Materia.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Juzgado  ON Expediente.idjuzgado = Juzgado.codigo " & _
    "Left Join Fiscalia ON Expediente.idfiscalia = Fiscalia.codigo " & _
    "Left Join Sala ON Expediente.idsala = Sala.codigo " & _
    "Left Join Institucion ON Expediente.idinstitucion = Institucion.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Expediente.idestado = Estado.codigo " & _
    "WHERE Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & " " & _
    strCriterio & " ORDER BY Expediente.fechaultimoacceso DESC "
    
    
    
    Dim objConexiones As New ClsConexion, Rs As New ADODB.Recordset
    
    Set Rs = objConexiones.Consulta(strSQL)
    
    If tDefecto.CodigoTipoPrograma = 1 Then
       Dim rptExpediente As rptExpediente
       Set rptExpediente = New rptExpediente
       
        Set rptExpediente.DataSource = Rs
        
        rptExpediente.Sections("sección1").Controls("TxtExpediente").DataField = "expediente"
        rptExpediente.Sections("sección1").Controls("TxtLegajo").DataField = "legajo"
        
        rptExpediente.Sections("sección1").Controls("TxtFechaInicio").DataField = "fechainicio"
        rptExpediente.Sections("sección1").Controls("TxtFechaFinal").DataField = "fechafinal"
        
        rptExpediente.Sections("sección1").Controls("TxtTipo").DataField = "tipo"
        rptExpediente.Sections("sección1").Controls("TxtDetalle").DataField = "detalle"
        rptExpediente.Sections("sección1").Controls("TxtDemandante").DataField = "demandante"
        rptExpediente.Sections("sección1").Controls("TxtDemandado").DataField = "demandado"
        rptExpediente.Sections("sección1").Controls("TxtParteCivil").DataField = "partecivil"
        
        rptExpediente.Sections("sección1").Controls("TxtRegion").DataField = "region"
        rptExpediente.Sections("sección1").Controls("TxtProvincia").DataField = "provincia"
        rptExpediente.Sections("sección1").Controls("TxtDistrito").DataField = "distrito"
        
        rptExpediente.Sections("sección1").Controls("TxtProceso").DataField = "proceso"
        rptExpediente.Sections("sección1").Controls("TxtMateria").DataField = "materia"
        rptExpediente.Sections("sección1").Controls("TxtFiscalia").DataField = "fiscalia"
        rptExpediente.Sections("sección1").Controls("TxtJuzgado").DataField = "juzgado"
        rptExpediente.Sections("sección1").Controls("TxtSala").DataField = "sala"
        rptExpediente.Sections("sección1").Controls("txtInstitucion").DataField = "institucion"
        
        rptExpediente.Sections("sección1").Controls("TxtNaturaleza").DataField = "naturaleza"
        rptExpediente.Sections("sección1").Controls("TxtEstado").DataField = "estado"
        rptExpediente.Sections("sección1").Controls("TxtMonto").DataField = "monto"
        
        'DptExpediente.Orientation = rptOrientLandscape
        
        'DptExpediente
        
        On Error Resume Next
           VerReporte rptExpediente
        On Error GoTo 0
        
    ElseIf tDefecto.CodigoTipoPrograma = 2 Then
       Dim rptTC As rptTribunalConstitucional
       Set rptTC = New rptTribunalConstitucional
       
        Set rptTC.DataSource = Rs
        
        rptTC.Sections("sección1").Controls("TxtExpediente").DataField = "expediente"
        rptTC.Sections("sección1").Controls("TxtLegajo").DataField = "legajo"
        
        rptTC.Sections("sección1").Controls("TxtFechaInicio").DataField = "fechainicio"
        rptTC.Sections("sección1").Controls("TxtFechaFinal").DataField = "fechafinal"
        
        rptTC.Sections("sección1").Controls("TxtDetalle").DataField = "detalle"
        rptTC.Sections("sección1").Controls("TxtDemandante").DataField = "demandante"
        rptTC.Sections("sección1").Controls("TxtDemandado").DataField = "demandado"
        rptTC.Sections("sección1").Controls("TxtParteCivil").DataField = "partecivil"
        
        rptTC.Sections("sección1").Controls("TxtRegion").DataField = "region"
        rptTC.Sections("sección1").Controls("TxtProvincia").DataField = "provincia"
        rptTC.Sections("sección1").Controls("TxtDistrito").DataField = "distrito"
        
        rptTC.Sections("sección1").Controls("TxtProceso").DataField = "proceso"
        rptTC.Sections("sección1").Controls("TxtMateria").DataField = "materia"
        rptTC.Sections("sección1").Controls("TxtFiscalia").DataField = "fiscalia"
        rptTC.Sections("sección1").Controls("TxtJuzgado").DataField = "juzgado"
        rptTC.Sections("sección1").Controls("TxtSala").DataField = "sala"
        rptTC.Sections("sección1").Controls("txtInstitucion").DataField = "institucion"
        
        rptTC.Sections("sección1").Controls("TxtNaturaleza").DataField = "naturaleza"
        rptTC.Sections("sección1").Controls("TxtEstado").DataField = "estado"
        rptTC.Sections("sección1").Controls("TxtMonto").DataField = "monto"

        
        On Error Resume Next
          VerReporte rptTC
        On Error GoTo 0
        
    End If
End Sub


Public Sub ReporteWord(strCriterio As String)

    If Trim(tDefecto.Campos) = "" Then MsgBox ("Ingrese campos"): Exit Sub
    
    If Trim(strCriterio) = "" Then Exit Sub
    
    strSQL = "SELECT " & tDefecto.Campos & " FROM Expediente " & _
    "Left Join UbigeoP  Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Materia  ON Expediente.idmateria = Materia.codigo " & _
    "Left Join Fiscalia  ON Expediente.idfiscalia = Fiscalia.codigo " & _
    "Left Join Juzgado  ON Expediente.idjuzgado = Juzgado.codigo " & _
    "Left Join Sala  ON Expediente.idsala = Sala.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Expediente.idestado = Estado.codigo " & _
    "WHERE Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & " " & strCriterio & ""
    
    Dim Informe As New ClsInformeWord
    
    With Informe
        .Campos = tDefecto.Encabezado
        .Titulo = tDefecto.Titulo
        .PIEDEPAGINA = tDefecto.PiePagina
        'Set .cnInt = Cn
        .Consulta = strSQL
        .Escribir
    End With
    
End Sub

Private Sub Class_Initialize()
    Set ObjFunciones = New ClsFunciones
End Sub
Public Sub Estadistica(bytOpcion As Byte)

    Dim strSqlProceso As String, strSqlEstado As String, strSqlUbicacion As String
    
    strSqlProceso = "SELECT Tipo.nombre As Tipo_Expediente, Naturaleza.nombre As Naturaleza, Proceso.nombre As Proceso, Count(expediente.idproceso) As Cantidad " & _
    "FROM Expediente Left Join UbigeoP Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Where Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & _
    "Group By Tipo.nombre, Naturaleza.nombre, Proceso.nombre " & _
    "Order by Tipo.nombre, Naturaleza.nombre, Proceso.nombre"
    
    strSqlEstado = "SELECT Tipo.nombre As Tipo_Expediente, Estado.nombre As Estado,  Count(expediente.idestado) As Cantidad " & _
    "FROM Expediente Left Join UbigeoP Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Expediente.idestado = Estado.codigo " & _
    "Where Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & _
    "Group By Tipo.nombre, Estado.nombre " & _
    "Order by Tipo.nombre, Estado.nombre"
    
    strSqlUbicacion = "SELECT Tipo.nombre As Tipo_Expediente, Ubigeo.region As Departamento, Ubigeo.provincia As Provincia, " & _
    "Ubigeo.distrito As Distrito, Count(expediente.codigo) As Cantidad " & _
    "FROM Expediente Left Join UbigeoP Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Expediente.idestado = Estado.codigo " & _
    "Where Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & _
    "Group By Tipo.nombre, Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito " & _
    "Order by Tipo.nombre, Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito"
        
    Dim objConexion As ClsConexion, Rs As New ADODB.Recordset
    Set objConexion = New ClsConexion
    
    If bytOpcion = 1 Then
        Set Rs = objConexion.Consulta(strSqlProceso)
        objConexion.ExcelRecordset Rs
    ElseIf bytOpcion = 2 Then
        Set Rs = objConexion.Consulta(strSqlEstado)
        objConexion.ExcelRecordset Rs
    ElseIf bytOpcion = 3 Then
        Set Rs = objConexion.Consulta(strSqlUbicacion)
        objConexion.ExcelRecordset Rs
    End If
    
End Sub

Public Function ConsultaDinamica(strCampos As String) As Variant
    
    Dim colSQL As Collection, colEncabezado As Collection, I As Integer
    Set colSQL = New Collection
    Set colEncabezado = New Collection
    
    
    
    colSQL.Add "Expediente.fechaingreso As FECHA_INGRESO,", "fechaingreso"
    colEncabezado.Add "FECHA INGRESO,", "fechaingreso"
    
    colSQL.Add "Tipo.nombre As TIPO,", "tipo"
    colEncabezado.Add "LEGAJO,", "tipo"
    
    colSQL.Add "TO_CHAR(Expediente.legajo,'0000') || '-' || Expediente.año  As LEGAJO,", "legajo"
    colEncabezado.Add "LEGAJO,", "legajo"
    
    colSQL.Add "Expediente.expediente AS EXPEDIENTE,", "expediente"
    colEncabezado.Add "EXPEDIENTE,", "expediente"
    
    colSQL.Add "Materia.nombre AS MATERIA,", "materia"
    colEncabezado.Add "MATERIA,", "materia"
    
    colSQL.Add "Expediente.demandante As DEMANDANTE,", "demandante"
    colEncabezado.Add "DEMANDANTE,", "demandante"
    
    colSQL.Add "Expediente.demandado AS DEMANDADO,", "demandado"
    colEncabezado.Add "DEMANDADO,", "demandado"
    
    colSQL.Add "Expediente.partecivil AS PARTE_CIVIL,", "partecivil"
    colEncabezado.Add "PARTE CIVIL,", "partecivil"
    
    colSQL.Add "Naturaleza.nombre AS NATURALEZA,", "naturaleza"
    colEncabezado.Add "NATURALEZA,", "naturaleza"
    
    colSQL.Add "Proceso.nombre AS PROCESO,", "proceso"
    colEncabezado.Add "PROCESO,", "proceso"
    
    colSQL.Add "Fiscalia.nombre AS FISCALIA,", "fiscalia"
    colEncabezado.Add "FISCALIA,", "fiscalia"
    
    colSQL.Add "Juzgado.nombre AS JUZGADO,", "juzgado"
    colEncabezado.Add "JUZGADO,", "juzgado"
    
    colSQL.Add "Ubigeo.region AS REGION,", "region"
    colEncabezado.Add "REGION,", "region"
    
    colSQL.Add "Ubigeo.provincia AS PROVINCIA,", "provincia"
    colEncabezado.Add "PROVINCIA,", "provincia"
    
    colSQL.Add "Ubigeo.distrito As DISTRITO,", "distrito"
    colEncabezado.Add "DISTRITO,", "distrito"
    
    colSQL.Add "Expediente.detalle AS DETALLE,", "detalle"
    colEncabezado.Add "DETALLE,", "detalle"
    
    colSQL.Add "Estado.nombre AS ESTADO,", "estado"
    colEncabezado.Add "ESTADO,", "estado"
    
    colSQL.Add "Sala.nombre AS SALA,", "sala"
    colEncabezado.Add "SALA,", "sala"
    
    Dim arrCampos, strSelect As String, strEncabezado As String
    
    arrCampos = Split(strCampos, "/")
    
    For I = LBound(arrCampos) To UBound(arrCampos)
        If arrCampos(I) <> "" Then
            strSelect = strSelect & colSQL(Mid(arrCampos(I), 2))
            strEncabezado = strEncabezado & colEncabezado(Mid(arrCampos(I), 2))
        End If
    Next I
    
    Set colSQL = Nothing
    Set colEncabezado = Nothing
    
    If Trim$(strSelect) <> "" Then
        strSelect = Left(Trim$(strSelect), Len(Trim$(strSelect)) - 1)
    End If
    If Trim$(strEncabezado) <> "" Then
        strEncabezado = Left(Trim$(strEncabezado), Len(Trim$(strEncabezado)) - 1)
    End If
    If Trim$(strSelect) = "" Then
        strSelect = " Expediente.codigo As CODIGO "
    End If
    
    ConsultaDinamica = Array(Trim$(strSelect), Trim$(strEncabezado))
    
End Function

