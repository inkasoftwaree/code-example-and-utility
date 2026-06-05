VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 2  'vbComplexBound
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsExpediente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo = "clsExpediente"
Private ObjFunciones As ClsFunciones
Dim strSQL As String

Public Function CriterioExpediente(ByRef strExpediente As String, _
    ByRef intLegajo As Integer, _
    ByRef strAño As String, _
    ByRef intIDTipo As Integer, _
    ByRef strDemandante As String, _
    ByRef strDemandado As String, _
    ByRef strParteCivil As String, _
    ByRef intIDNaturaleza As Integer, _
    ByRef intIDProceso As Integer, _
    ByRef intIDMateria As Integer, _
    ByRef intIDFiscalia As Integer, _
    ByRef intIDJuzgado As Integer, _
    ByRef intIDSala As Integer, _
    ByRef intIDInstitucion As Integer, _
    ByRef intIDEstado As Integer, _
    ByRef strDetalle As String, _
    ByRef intIDRegion As Integer, _
    ByRef intIDProvincia As Integer, _
    ByRef intIDDistrito As Integer, _
    Optional ByRef intLegajoBusca As Integer = 0, _
    Optional ByRef strFechaInicial As String = "", _
    Optional ByRef strFechaFinal As String = "") As String
    
    Dim strCriterio As String
    If Trim(strFechaInicial) <> "" And Trim(strFechaFinal) <> "" Then
        strCriterio = " AND (Expediente.fechaingreso BETWEEN '" & Format(strFechaInicial, "dd/MM/yyyy") & "' AND '" & Format(strFechaFinal, "dd/MM/yyyy") & "') "
    End If
    
    If intLegajoBusca > 0 Then
        strCriterio = strCriterio & " AND (Expediente.legajo >= " & intLegajo & " AND Expediente.legajo <= " & intLegajoBusca & " AND Expediente.año = '" & Year(strAño) & "')"
    ElseIf intLegajo > 0 Then
        strCriterio = strCriterio & " AND (Expediente.legajo = " & intLegajo & " AND Expediente.año = '" & Year(strAño) & "')"
    End If
    
    If Trim(strExpediente) <> "" Then
        strCriterio = strCriterio & " AND Expediente.expediente LIKE '%" & Trim(strExpediente) & "%' "
    End If
    
    If intIDTipo <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idtipo = " & intIDTipo
    End If
    
    If strDemandante <> "" And strDemandado = "" Then
        strCriterio = strCriterio & " AND (UPPER(Expediente.demandado) LIKE '%" & UCase(Trim(strDemandante)) & "%'   or UPPER(Expediente.demandante) LIKE '%" & UCase(Trim(strDemandante)) & "%'  ) "
    End If
    
    If strDemandante = "" And strDemandado <> "" Then
        strCriterio = strCriterio & " AND (UPPER(Expediente.demandado) LIKE '%" & UCase(Trim(strDemandado)) & "%'   or UPPER(Expediente.demandante) LIKE '%" & UCase(Trim(strDemandado)) & "%'  ) "
    End If
    
    If strParteCivil <> "" Then
        strCriterio = strCriterio & " AND (UPPER(Expediente.partecivil) LIKE '%" & UCase(Trim(strParteCivil)) & "%') "
    End If
    
    If intIDProceso <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idproceso  = " & intIDProceso & " "
    End If
    
    If intIDNaturaleza <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idnaturaleza = " & intIDNaturaleza & " "
    End If
    
    If intIDMateria <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idmateria  = " & intIDMateria & " "
    End If
    
    If intIDFiscalia <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idfiscalia  = " & intIDFiscalia & " "
    End If
    
    If intIDJuzgado <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idjuzgado  = " & intIDJuzgado & " "
    End If
    
    If intIDSala <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idsala  = " & intIDSala & " "
    End If
    
    If intIDInstitucion <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idinstitucion  = " & intIDInstitucion & " "
    End If
    
    If intIDEstado <> 0 Then
        strCriterio = strCriterio & " AND Expediente.idestado = " & intIDEstado & " "
    End If
    
    'If Trim(strDetalle) <> "" Then
    '   strCriterio = strCriterio & " AND (Expediente.detalle LIKE '%" & UCase(Trim(strDetalle)) & "%' OR " & _
    '    "DIFFERENCE(Expediente.detalle,'" & UCase(Trim(strDetalle)) & "') > 3) "
    'End If
    
    '  If Trim(TxtDetalle.Text) <> "" Then
    '      strCriterio = SQLParams(" AND (Expediente.demandante LIKE '%?%' OR Expediente.demandado LIKE '%?%' OR " & _
    '      "Expediente.partecivil LIKE '%?%' OR Expediente.detalle LIKE '%?%' OR   " & _
    '      "DIFFERENCE(Expediente.demandante,'?') >= 3 OR DIFFERENCE(Expediente.demandado,'?') >= 3 OR " & _
    '      "DIFFERENCE(Expediente.partecivil,'?') >= 3 OR DIFFERENCE(Expediente.detalle,'?') >= 3 ) ", _
    '      Trim(TxtDetalle.Text), Trim(TxtDetalle.Text), Trim(TxtDetalle.Text), Trim(TxtDetalle.Text), _
    '      Trim(TxtDetalle.Text), Trim(TxtDetalle.Text), Trim(TxtDetalle.Text), Trim(TxtDetalle.Text))
    '  End If
    
    
    '  If Trim(TxtDetalle.Text) <> "" Then
    '      strCriterio = SQLParams(" AND (DIFFERENCE(Expediente.demandante,'?') > 3 OR Expediente.demandante LIKE '%?%' ) ", _
    '       Trim(TxtDetalle.Text), Trim(TxtDetalle.Text))
    '  End If
    
    ''"SELECT * FROM tblUser WHERE SOUNDEX(lastName) LIKE SOUNDEX('smi%')"
    
    If intIDRegion <> 0 Then
        strCriterio = strCriterio & " AND Ubigeo.ubiregion  = " & intIDRegion & " "
    End If
    
    If intIDProvincia <> 0 Then
        strCriterio = strCriterio & " AND Ubigeo.ubiprovincia = " & intIDProvincia & " "
    End If
    
    If intIDDistrito <> 0 Then
        strCriterio = strCriterio & " AND Ubigeo.ubidistrito  = " & intIDDistrito & " "
    End If
    
    CriterioExpediente = strCriterio
    
End Function

Public Function MuestraExpedientes(strCriterio As String) As ADODB.Recordset
    'tx_fecha_final = Mid(tx_fecha_final, 7, 2) & "/" & Mid(tx_fecha_final, 5, 2) & "/" & Mid(tx_fecha_final, 1, 4)
    strSQL = "SELECT Expediente.codigo AS codigo, Expediente.legajo AS legajo, " & _
    "Expediente.año AS año, Tipo.nombre AS Tipo, " & _
    "TO_CHAR(Expediente.legajo,'0000') || '-' || Expediente.año  As LEGAJOCOMPLETO, " & _
    "substr(Expediente.fe_inicio,7,2)||'/'||substr(Expediente.fe_inicio,5,2)||'/'||substr(Expediente.fe_inicio,1,4) AS fechainicio_," & _
    "substr(Expediente.fe_final,7,2)||'/'||substr(Expediente.fe_final,5,2)||'/'||substr(Expediente.fe_final,1,4) AS fechafinal_, Expediente.Expediente AS EXPEDIENTE, Naturaleza.nombre Naturaleza, Proceso.nombre AS Proceso, Materia.nombre as Materia, " & _
    "Expediente.demandante AS DEMANDANTE, Expediente.demandado As DEMANDADO, Expediente.partecivil As PARTECIVIL,  " & _
    "Juzgado.nombre As Juzgado, Fiscalia.nombre As Fiscalia, Sala.nombre As Sala, Institucion.nombre As Institucion,  Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
    "Expediente.detalle AS DETALLE, Estado.nombre as Estado, Expediente.monto AS monto, Expediente.idmateria AS idmateria, Expediente.idnaturaleza AS idnaturaleza, Expediente.idestado AS idestado, Expediente.idjuzgado AS idjuzgado, Expediente.idsala AS idsala, Expediente.idproceso AS idproceso, Expediente.idfiscalia As idfiscalia, " & _
    "Ubigeo.ubiregion AS idregion, Ubigeo.ubiprovincia AS idprovincia, Ubigeo.ubidistrito AS iddistrito, Expediente.idtipo as idtipo, " & _
      "Expediente.fe_inicio AS fechainicio, Expediente.fe_final AS fechafinal " & _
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
    "WHERE RowNum < 200 And Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & " " & strCriterio & _
    " Order By Expediente.fechaultimoacceso DESC "
    
    Dim objConexion As New ClsConexion
    Set MuestraExpedientes = objConexion.Consulta(strSQL)
    Set objConexion = Nothing
    
End Function

Public Function MuestraExpedientesEliminados(strCriterio As String) As ADODB.Recordset
    
    
    strSQL = "SELECT Elimina.codigo AS codigo,  Elimina.legajo AS legajo, " & _
    "Elimina.año AS año,  Tipo.nombre AS Tipo, TO_CHAR(Elimina.legajo,'0000') || '-' || Elimina.año AS legajocompleto, " & _
    "Elimina.Expediente AS Expediente, Naturaleza.nombre Naturaleza, Proceso.nombre AS Proceso, Materia.nombre as Materia, " & _
    "Elimina.demandante AS Demandante, Elimina.demandado As Demandado, Elimina.partecivil As Partecivil,  " & _
    "Juzgado.nombre As Juzgado, Fiscalia.nombre As Fiscalia, Sala.nombre As Sala, Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
    "Elimina.detalle AS Detalle, Estado.nombre as Estado, Elimina.monto AS monto, Elimina.idmateria AS idmateria, Elimina.idnaturaleza AS idnaturaleza, Elimina.idestado AS idestado, Elimina.idjuzgado AS idjuzgado, Elimina.idsala AS idsala, Elimina.idproceso AS idproceso, Elimina.idfiscalia As idfiscalia, " & _
    "Ubigeo.ubiregion AS idregion, Ubigeo.ubiprovincia AS idprovincia, Ubigeo.ubidistrito AS iddistrito, Elimina.idtipo as idtipo " & _
    "FROM " & _
    "Elimina Left Join UbigeoP Ubigeo ON Elimina.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Elimina.idtipo = Tipo.codigo " & _
    "Left Join Materia ON Elimina.idmateria = Materia.codigo " & _
    "Left Join Proceso  ON Elimina.idproceso = Proceso.codigo " & _
    "Left Join Juzgado  ON Elimina.idjuzgado = Juzgado.codigo " & _
    "Left Join Fiscalia ON Elimina.idfiscalia = Fiscalia.codigo " & _
    "Left Join Sala ON Elimina.idsala = Sala.codigo " & _
    "Left Join Naturaleza  ON Elimina.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Elimina.idestado = Estado.codigo " & _
    "WHERE Elimina.codigo <> 0 " & strCriterio & " ORDER BY Elimina.fechaelimina DESC "
    
    Dim objConexion As New ClsConexion
    Set MuestraExpedientesEliminados = objConexion.Consulta(strSQL)
    Set objConexion = Nothing
    
End Function
Public Function CantidadEncontrada(strCriterio As String) As Integer
    
    
    strSQL = "SELECT COUNT(Expediente.codigo) As Cantidad " & _
    "FROM Expediente Left Join UbigeoP Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "Left Join Tipo ON Expediente.idtipo = Tipo.codigo " & _
    "Left Join Materia  ON Expediente.idmateria = Materia.codigo " & _
    "Left Join Proceso  ON Expediente.idproceso = Proceso.codigo " & _
    "Left Join Juzgado  ON Expediente.idjuzgado = Juzgado.codigo " & _
    "Left Join Fiscalia ON Expediente.idfiscalia = Fiscalia.codigo " & _
    "Left Join Sala ON Expediente.idsala = Sala.codigo " & _
    "Left Join Naturaleza  ON Expediente.idnaturaleza = Naturaleza.codigo " & _
    "Left Join Estado  ON Expediente.idestado = Estado.codigo " & _
    "WHERE Expediente.idtipoprograma = " & tDefecto.CodigoTipoPrograma & strCriterio
    
    Dim objConexion As New ClsConexion, Rs As New ADODB.Recordset
    Set Rs = objConexion.Consulta(strSQL)
    If Rs.RecordCount <> 0 Then
        CantidadEncontrada = Rs!Cantidad
    End If
    Set objConexion = Nothing
    
End Function

Public Function ActualizaExpediente(bytOpcion As Byte, _
    strFechaInicio As String, strFechaFinal As String, _
    strExpediente As String, _
    intLegajo As Integer, _
    strAño As String, _
    intIDTipo As Integer, _
    strDemandante As String, _
    strDemandado As String, _
    strParteCivil As String, _
    intIDNaturaleza As Integer, _
    intIDProceso As Integer, _
    intIDMateria As Integer, _
    intIDFiscalia As Integer, _
    intIDJuzgado As Integer, _
    intIDSala As Integer, _
    intIDInstitucion As Integer, _
    intIDEstado As Integer, _
    dblMonto As Double, _
    strDetalle As String, _
    intIDRegion As Integer, _
    intIDProvincia As Integer, _
    intIDDistrito As Integer, _
    intIDTrabajador As Integer, _
    intIDMaquina As Integer, _
    intIDUsuario As Integer, Optional intCodigo As Integer) As Integer
    
    ActualizaExpediente = 0
    On Error GoTo ControlErrores
    Dim objConexion As New ClsConexion, strUbigeo As String * 6, intResultado As Integer
    strUbigeo = (String(2 - Len(Trim$(intIDRegion)), "0") & intIDRegion & _
    String$(2 - Len(Trim$(intIDProvincia)), "0") & intIDProvincia & _
    String$(2 - Len(Trim$(intIDDistrito)), "0") & intIDDistrito)
    
    If intIDTipo <= 0 And tDefecto.CodigoTipoPrograma = 1 Then
        MsgBox ("Falta ingresar tipo de expediente")
        Exit Function
    End If
    
    If intLegajo <= 0 Then
        MsgBox ("Falta ingresar legajo")
        Exit Function
    End If
    
    If strDetalle = "" Then
        MsgBox ("Falta ingresar detalle")
        Exit Function
    End If
    
    If strExpediente = "" Then
        MsgBox ("Falta ingresar expediente")
        Exit Function
    End If
    
    Dim A As Date, B As Date
    
    If strFechaInicio = "" Then
        strFechaInicio = ""
      Else
        strFechaInicio = strFechaInicio
    End If
    
    If strFechaFinal = "" Then
        strFechaFinal = ""
        'B = Null
            Else
        strFechaFinal = strFechaFinal
    End If
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    
    cmd.ActiveConnection = objConexion.Conexion
    cmd.CommandType = adCmdStoredProc
    
    cmd.CommandText = "pActualizacion"
    
    strDetalle = ObjFunciones.ReemplazarCaracter(strDetalle)
    strDemandante = ObjFunciones.ReemplazarCaracter(strDemandante)
    strDemandado = ObjFunciones.ReemplazarCaracter(strDemandado)
    strParteCivil = ObjFunciones.ReemplazarCaracter(strParteCivil)
    strExpediente = ObjFunciones.ReemplazarCaracter(strExpediente)
    
    cmd.Parameters.Append cmd.CreateParameter("bytOpcion", adInteger, adParamInput, , bytOpcion)
    cmd.Parameters.Append cmd.CreateParameter("bytTipo", adInteger, adParamInput, , tDefecto.CodigoTipoPrograma)
    cmd.Parameters.Append cmd.CreateParameter("strFechaInicio", adVarChar, adParamInput, 10, strFechaInicio)
    cmd.Parameters.Append cmd.CreateParameter("strFechaFinal", adVarChar, adParamInput, 10, strFechaFinal)
    cmd.Parameters.Append cmd.CreateParameter("strExpediente", adVarChar, adParamInput, 200, strExpediente)
    cmd.Parameters.Append cmd.CreateParameter("intLegajo", adInteger, adParamInput, , intLegajo)
    cmd.Parameters.Append cmd.CreateParameter("strAño", adVarChar, adParamInput, 4, strAño)
    cmd.Parameters.Append cmd.CreateParameter("intIDTipo", adInteger, adParamInput, , intIDTipo)
    cmd.Parameters.Append cmd.CreateParameter("strDemandante", adVarChar, adParamInput, 480, strDemandante)
    cmd.Parameters.Append cmd.CreateParameter("strDemandado", adVarChar, adParamInput, 480, strDemandado)
    cmd.Parameters.Append cmd.CreateParameter("strParteCivil", adVarChar, adParamInput, 480, strParteCivil)
    cmd.Parameters.Append cmd.CreateParameter("intIDNaturaleza", adInteger, adParamInput, , intIDNaturaleza)
    cmd.Parameters.Append cmd.CreateParameter("intIDProceso", adInteger, adParamInput, , intIDProceso)
    cmd.Parameters.Append cmd.CreateParameter("intIDMateria", adInteger, adParamInput, , intIDMateria)
    cmd.Parameters.Append cmd.CreateParameter("intIDFiscalia", adInteger, adParamInput, , intIDFiscalia)
    cmd.Parameters.Append cmd.CreateParameter("intIDJuzgado", adInteger, adParamInput, , intIDJuzgado)
    cmd.Parameters.Append cmd.CreateParameter("intIDSala", adInteger, adParamInput, , intIDSala)
    cmd.Parameters.Append cmd.CreateParameter("intIDInstitucion", adInteger, adParamInput, , intIDInstitucion)
    cmd.Parameters.Append cmd.CreateParameter("intIDEstado", adInteger, adParamInput, , intIDEstado)
    cmd.Parameters.Append cmd.CreateParameter("dblMonto", adInteger, adParamInput, , dblMonto)
    cmd.Parameters.Append cmd.CreateParameter("strDetalle", adVarChar, adParamInput, 10000, strDetalle)
    cmd.Parameters.Append cmd.CreateParameter("strUbigeo", adVarChar, adParamInput, 6, strUbigeo)
    cmd.Parameters.Append cmd.CreateParameter("intIDTrabajador", adInteger, adParamInput, , intIDTrabajador)
    cmd.Parameters.Append cmd.CreateParameter("intIDMaquina", adInteger, adParamInput, , intIDMaquina)
    cmd.Parameters.Append cmd.CreateParameter("intIDUsuario", adInteger, adParamInput, , intIDUsuario)
    cmd.Parameters.Append cmd.CreateParameter("intCodigo", adInteger, adParamInput, , intCodigo)
    
    cmd.Execute intResultado
    MsgBox ("El registro se guardo correctamente")
    
    ActualizaExpediente = intResultado
    Set objConexion = Nothing
    Set cmd = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    Set cmd = Nothing
    MostrarError Err, strModulo, "ActualizaExpediente"
    
End Function

Private Function Repetido(ByRef intLegajo As Integer, ByRef strAno As String, ByRef intIDTipo As Integer) As Boolean
    Repetido = False
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    strSQL = "SELECT legajo, año FROM Expediente WHERE idtipoprograma = " & tDefecto.CodigoTipoPrograma & " And " & _
    "legajo = " & intLegajo & " And año = '" & strAno & "' AND idtipo = " & intIDTipo
    
    Set Rs = objConexion.Consulta(strSQL)
    If Rs.RecordCount <> 0 Then
        Repetido = True
    End If
    Set objConexion = Nothing
    Set Rs = Nothing
End Function

Function EliminarExpediente(intCodigo As Integer, intIDPersonal As Integer, _
    intIDMaquina As Integer, intIDUsuario As Integer) As String
    
    On Error GoTo ControlErrores
    
    If MsgBox("", vbYesNo) = vbYes Then
        Dim objConexion As ClsConexion, intResultado As Integer
        Set objConexion = New ClsConexion
        
        
        
        Dim cmd As ADODB.Command
        Set cmd = New ADODB.Command
        
        cmd.ActiveConnection = objConexion.Conexion
        cmd.CommandType = adCmdStoredProc
        
        cmd.CommandText = "pInsertaEliminados"
        
        
        cmd.Parameters.Append cmd.CreateParameter("intCodigo", adInteger, adParamInput, , intCodigo)
        cmd.Parameters.Append cmd.CreateParameter("intIDUsuario", adInteger, adParamInput, , intIDPersonal)
        cmd.Parameters.Append cmd.CreateParameter("intIDMaquina", adInteger, adParamInput, , intIDMaquina)
        cmd.Parameters.Append cmd.CreateParameter("intIDPerfil", adInteger, adParamInput, , intIDUsuario)
        
        cmd.Execute
        
        intResultado = objConexion.Actualizacion("Delete From Expediente Where codigo = " & intCodigo)
        MsgBox ("El registro se elimino")
    End If
    Set cmd = Nothing
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set cmd = Nothing
    Set objConexion = Nothing
    MostrarError Err, strModulo, "EliminarExpediente"
    
End Function

Private Sub Class_Initialize()
    Set ObjFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set ObjFunciones = Nothing
End Sub


'Public Function RestauraExpedienteEliminado(varCodigo As Integer, _
'    varLegajo As Integer, _
'    varAño As String, _
'    varIDTipo As Integer) As String
'
'    On Error GoTo ControlErrores
'    Dim objConexion As New ClsConexion, varResultado As Integer
'
'    If Repetido(varLegajo, varAño, varIDTipo) = True Then
'        Err.Raise 1
'    Else
'        varSql = "INSERT INTO Expediente (fechaultimoacceso, monto, demandante, demandado, partecivil, " & _
'        "idtipo, legajo, año, expediente, idjuzgado, idmateria, idsala, idnaturaleza, idproceso, " & _
'        "idestado, detalle, ubigeo, fechaingreso, idingreso, idmaquinaingreso, idusuarioingreso, " & _
'        "fechaedicion, idedicion, idmaquinaedicion, idusuarioedicion) " & _
'        "SELECT GETDATE(), monto, demandante, demandado, partecivil, " & _
'        "idtipo, legajo, año, expediente, idjuzgado, idmateria, idsala, idnaturaleza, idproceso, " & _
'        "idestado, detalle, ubigeo, fechaingreso, idingreso, idmaquinaingreso, idusuarioingreso, " & _
'        "fechaedicion, idedicion, idmaquinaedicion, idusuarioedicion " & _
'        "FROM Elimina WHERE CODIGO = '" & varCodigo & "' "
'        varResultado = objConexion.Actualizacion(varSql)
'        varResultado = objConexion.Actualizacion("DELETE FROM Elimina WHERE codigo = " & varCodigo)
'    End If
'
'    If varResultado > 0 Then MsgBox ("El registro se restauro correctamente")
'    Set objConexion = Nothing
'    Exit Function
'ControlErrores:
'    If Err.Number = 1 Then
'        RestauraExpedienteEliminado = "Por favor ingrese numero diferente legajo, ya que el legajo esta repetido"
'    ElseIf Err.Number <> 0 Then
'        RestauraExpedienteEliminado = "hubo un error al recuperar el expediente, consulte a su administrador"
'    End If
'    Err.Clear
'    Set objConexion = Nothing
'    Exit Function
'    Resume Next
'End Function
Public Sub Update(strCampo As String, intCodigo As Integer, strTexto As String)
    
    strSQL = "UPDATE Expediente SET fechaultimoacceso = SYSDATE, " & strCampo & _
    " = '" & ObjFunciones.ReemplazarCaracter(strTexto) & "', fechaedicion = SYSDATE, " & _
    "idedicion = " & TUsuario.Codigo & ", " & _
    "idmaquinaedicion = " & TSistema.IDNombreMaquina & ", " & _
    "idusuarioedicion = " & TSistema.IDUsuarioMaquina & " WHERE codigo = " & intCodigo
    If MsgBox("El regitro se modificara, ¿esta seguro(a)?", vbYesNo) = vbYes Then
        Dim objConexion As New ClsConexion, intResultado As Integer
        intResultado = objConexion.Actualizacion(strSQL)
        MsgBox ("Se modifico el registro correctamente")
        Set objConexion = Nothing
    End If
    
End Sub
