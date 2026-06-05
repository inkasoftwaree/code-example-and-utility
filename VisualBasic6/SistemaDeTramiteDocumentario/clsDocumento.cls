VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo As String = "clsDocumento"
Private objFunciones As ClsFunciones, strSql As String


Function Criterio(bolFecha As Boolean, bytTipo As Byte, strFecha1 As String, strFecha2 As String, _
    intIDTipoExpediente As Integer, intExpediente As Integer, strAno As String, _
    intIDProcedencia As Integer, intIDMateria As Integer, intIDRegion As Integer, _
    intIDProvincia As Integer, intIDDistrito As Integer, intIDTipoDocumento As Integer, _
    strNumeroDocumento As String, strRecurrente As String, strDNI As String, _
    strCargo As String, intEscritoNumero As Integer, strEscritoLetra As String, _
    strAsunto As String, intIDResponsable As Integer, intIDEstado As Integer) As Variant
    
    Dim strCriterioExpediente  As String, strCriterioEscrito As String
    
    
    If intIDTipoExpediente <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Expediente.idtipo  = " & intIDTipoExpediente & " "
    End If
    
    If intExpediente <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Expediente.expediente = " & intExpediente & " AND Expediente.año = '" & strAno & "' "
    End If
    
    If intIDProcedencia <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Expediente.idprocedencia  = " & intIDProcedencia & " "
    End If
    
    If intIDMateria <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Expediente.idmateria = " & intIDMateria & " "
    End If
    
    If intIDRegion <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Ubigeo.ubiregion = " & intIDRegion & " "
    End If
    
    If intIDProvincia <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Ubigeo.ubiprovincia = " & intIDProvincia & " "
    End If
    
    If intIDDistrito <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND Ubigeo.ubidistrito = " & intIDDistrito & " "
    End If
    
    'Parametros del Expediente
    If intIDResponsable <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND (Expediente.idresponsable = " & intIDResponsable & ") "
        'sCriterioEscrito = sCriterioEscrito & " AND (Documento.idtiene = '" & Trim(LblIDPersona.Caption) & "') "
    End If
    
    If intIDEstado <> 0 Then
        strCriterioExpediente = strCriterioExpediente & " AND (Expediente.idestado = " & intIDEstado & ") "
        'sCriterioEscrito = sCriterioEscrito & " AND (Documento.idestadoescrito = '" & Trim(LblIDEstado.Caption) & "') "
    End If
    
    'Fin de Parametros del Expediente
    
    If bolFecha = True Then
        If bytTipo = 0 Then
            strCriterioEscrito = strCriterioEscrito & " AND (Documento.fechaingreso BETWEEN '" & strFecha1 & "' AND '" & strFecha2 & "') "
        ElseIf bytTipo = 1 Then
            strCriterioExpediente = strCriterioExpediente & " AND (Expediente.fechaingreso BETWEEN '" & strFecha1 & "' AND '" & strFecha2 & "') "
        End If
    End If
    
    If intIDTipoDocumento <> 0 Then
        strCriterioEscrito = strCriterioEscrito & " AND Documento.idtipo = '" & intIDTipoDocumento & "' "
    End If
    
    If strNumeroDocumento <> "" Then
        strCriterioEscrito = strCriterioEscrito & " AND Documento.numero LIKE '%" & strNumeroDocumento & "%' "
    End If
    
    If strRecurrente <> "" Then
        strCriterioEscrito = strCriterioEscrito & objFunciones.Parametros(" AND (Documento.recurrente LIKE '%?%' OR DIFFERENCE(Documento.recurrente,'?') > 3) ", strRecurrente, strRecurrente)
    End If
    
    If strDNI <> "" Then
        strCriterioEscrito = strCriterioEscrito & " AND Documento.le LIKE '%" & strDNI & "%' "
    End If
    
    If strCargo <> "" Then
        strCriterioEscrito = strCriterioEscrito & objFunciones.Parametros(" AND (Documento.cargo LIKE '%?%' OR DIFFERENCE(Documento.cargo,'?') > 3) ", strCargo, strCargo)
    End If
    
    If intEscritoNumero <> 0 Then
        strCriterioEscrito = strCriterioEscrito & " AND Documento.escritonumero = " & intEscritoNumero & " "
    End If
    
    If strEscritoLetra <> "" Then
        strCriterioEscrito = strCriterioEscrito & " AND Documento.escritoletra = '" & strEscritoLetra & "' "
    End If
    
    If strAsunto <> "" Then
        strCriterioEscrito = strCriterioEscrito & objFunciones.Parametros(" AND (Documento.asunto LIKE '%?%' OR DIFFERENCE(Documento.asunto,'?') > 3) ", strAsunto, strAsunto)
    End If
    
    Criterio = Array(strCriterioExpediente, strCriterioEscrito)
    
    If Trim(strCriterioEscrito) = "" And Trim(strCriterioExpediente) = "" Then
        MsgBox ("Por favor Ingrese Algun Criterio")
        Criterio = Array("Nancy", "Nancy")
    End If
    
End Function

Public Function Edita(intCodigo As Integer) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    Dim strCriterio As String
    
    strSql = "SELECT Documento.codigo AS Codigo, Documento.fax As fax, Documento.idexpediente AS idexpediente, " & _
    "Expediente.idprocedencia AS idprocedencia, Expediente.idmateria AS idmateria, " & _
    "Expediente.idtipo AS idtipoexpediente, " & _
    "REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) AS Expediente, " & _
    "Expediente.año AS año, REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
    "Documento.escritoletra AS escritoletra, Documento.direccion AS direccion, " & _
    "Documento.idtipo AS idtipo, Documento.numero AS numero, Documento.recurrente AS recurrente, " & _
    "Documento.Asunto AS asunto, Documento.folios AS folios, Documento.cargo AS cargo, Documento.le AS le, " & _
    "Documento.fechaenvio AS fechaenvio, " & _
    "Documento.fechaingreso AS fechaingresoescrito, Documento.recepcion AS fecharecepcionescrito, " & _
    "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsableescrito, " & _
    "Documento.idestadoescrito As idestadoescrito, " & _
    "Documento.observacion AS observacionescrito, Documento.nota As nota, " & _
    "Expediente.ubigeo As ubigeo, " & _
    "Documento.idtiene AS idtiene, Expediente.recepcion AS recepcionexpediente, " & _
    "Expediente.idestado AS idestadoexpediente, " & _
    "Expediente.idresponsable As idresponsableexpediente " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN Personal ON Documento.idtiene = Personal.codigo " & _
    "WHERE Documento.codigo = " & intCodigo & " ORDER BY Documento.fechaingreso DESC"
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Set Edita = objConexion.Consulta(strSql)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Edita"
    
End Function


Public Function InsertaEscrito(bolExpediente As Boolean, bytAccion As Byte, _
    strFechaIngreso As String, bytFax, _
    intIDExpediente As Integer, _
    strEscritoNumero As Integer, strEscritoLetra As String, _
    strDireccion As String, intIDTipoDocumento As Integer, _
    strNumero As String, strRecurrente As String, strDNI As String, _
    strTelefono As String, strCorreo As String, strAsunto As String, _
    intFolios As Integer, strCargo As String, intIDEstadoEscrito As Integer, _
    Optional intCodigo As Integer = 0) As Integer
    On Error GoTo ControlErrores
    
    If bolExpediente = True Then
        If intIDExpediente = 0 Then
            MsgBox ("Por favor ingrese Numero de Expediente")
            Exit Function
        End If
        If Trim$(strEscritoNumero) = "" Then
            MsgBox ("Por favor ingrese número de escrito")
            Exit Function
        End If
        If Trim(strEscritoLetra) = "" Then
            MsgBox ("Por favor ingrese letra de escrito")
            Exit Function
        End If
    End If
    If Trim$(strAsunto) = "" Then
        MsgBox ("Por favor ingrese asunto")
        Exit Function
    End If
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    
    If bytAccion = 1 Then
        If bolExpediente = True Then
            If BuscaEscrito(bytAccion, intIDExpediente, strEscritoNumero, strEscritoLetra) = True Then
                MsgBox ("El Escrito ya Existe")
                Exit Function
            End If
        End If
        
        strSql = objFunciones.Parametros( _
        "INSERT INTO Documento(idexpediente, fax, escritonumero, escritoletra, " & _
        "direccion, idtipo, numero, recurrente, correo, telefono, asunto, folios, " & _
        "cargo, le, ingreso, fechaingreso, idestadoescrito, idtiene, recepcion) VALUES " & _
        "(?,'?',?,'?','?',?,'?','?','?','?','?',?,'?','?','?','?','0','?','?') ", _
        intIDExpediente, bytFax, strEscritoNumero, UCase(strEscritoLetra), _
        objFunciones.ReemplazarCaracter(strDireccion), intIDTipoDocumento, objFunciones.ReemplazarCaracter(strNumero), _
        objFunciones.ReemplazarCaracter(strRecurrente), _
        strCorreo, objFunciones.ReemplazarCaracter(strTelefono), objFunciones.ReemplazarCaracter(strAsunto), _
        intFolios, objFunciones.ReemplazarCaracter(strCargo), _
        strDNI, TUsuario.Codigo, Format(strFechaIngreso, strFormatoFecha), TUsuario.Codigo, _
        Format(strFechaIngreso, strFormatoFecha))
        
        objConexion.EjecutarConectados
        objConexion.CmConectado.CommandText = strSql
        objConexion.CmConectado.Execute
        
        objConexion.CmConectado.CommandText = "SELECT SCOPE_IDENTITY() AS CODIGO"
        Set Rs = objConexion.CmConectado.Execute
        objConexion.CmConectado.Execute
        If Rs.RecordCount <> 0 Then
            InsertaEscrito = 0 & Rs!Codigo
        End If
        
    ElseIf bytAccion = 2 Then
        
        If bolExpediente = True Then
            If BuscaEscrito(bytAccion, intIDExpediente, strEscritoNumero, strEscritoLetra) = True Then
                MsgBox ("El Escrito ya Existe")
                Exit Function
            End If
        End If
        
        strSql = "UPDATE Documento SET fax = '?', escritonumero = ?, escritoletra = '?', direccion = '?', " & _
        "idtipo = '?', numero = '?',  recurrente = '?', telefono = '?', correo = '?', " & _
        "asunto = '?', folios = '?', cargo = '?', le = '?', edicion = '?', " & _
        "fechaedicion = GETDATE() WHERE codigo = ? "
        
        objConexion.Actualizacion ( _
        objFunciones.Parametros( _
        strSql, bytFax, strEscritoNumero, UCase(strEscritoLetra), objFunciones.ReemplazarCaracter(strDireccion), _
        intIDTipoDocumento, objFunciones.ReemplazarCaracter(strNumero), objFunciones.ReemplazarCaracter(strRecurrente), _
        objFunciones.ReemplazarCaracter(strTelefono), strCorreo, objFunciones.ReemplazarCaracter(strAsunto), _
        intFolios, objFunciones.ReemplazarCaracter(strCargo), strDNI, TUsuario.Codigo, intCodigo))
        
        InsertaEscrito = intCodigo
        
    End If
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "InsertaEscrito"
End Function


Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub

Function InsertaExpediente(bolExpediente As Boolean, strFechaIngreso As String, _
    intIDTipo As Integer, intIDArea As Integer, intExpediente As Integer, _
    strAno As String, intIDProcedencia As Integer, intIDMateria As Integer, _
    intIDSubMateria As Integer, _
    intIDRegion As Integer, intIDProvincia As Integer, _
    intIDDistrito As Integer) As Integer
    
    On Error GoTo ControlErrores
    
    InsertaExpediente = 0
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset, strUbigeo As String
    Set objConexion = New ClsConexion
    
    If bolExpediente = True Then
        strSql = "SELECT Expediente.codigo AS codigo FROM Expediente " & _
        "WHERE Expediente.idtipo = '?' AND Expediente.expediente = ? AND Expediente.año = ? "
        
        Set Rs = objConexion.Consulta(objFunciones.Parametros(strSql, intIDTipo, intExpediente, strAno))
        
        If Rs.RecordCount <> 0 Then
            InsertaExpediente = 0 & Rs!Codigo
        End If
    End If
    
    
    If InsertaExpediente = 0 Then
        
        strUbigeo = (String(2 - Len(Trim$(intIDRegion)), "0") & intIDRegion & _
        String$(2 - Len(Trim$(intIDProvincia)), "0") & intIDProvincia & _
        String$(2 - Len(Trim$(intIDDistrito)), "0") & intIDDistrito)
        
        strSql = objFunciones.Prm("INSERT INTO Expediente (fechaingreso'?',ingreso'?', idtipo?, " & _
        "idarearecepcion?, expediente?, año'?', idprocedencia?, idmateria?, idsubmateria?, ubigeo'?', " & _
        "idestado?, idtiene?, recepcion'?')", _
        Format(strFechaIngreso, strFormatoFecha), TUsuario.Codigo, intIDTipo, intIDArea, _
        intExpediente, strAno, intIDProcedencia, intIDMateria, intIDSubMateria, strUbigeo, _
        "0", TUsuario.Codigo, Format(strFechaIngreso, strFormatoFecha))
        
        objConexion.EjecutarConectados
        objConexion.CmConectado.CommandText = strSql
        objConexion.CmConectado.Execute
        
        objConexion.CmConectado.CommandText = "SELECT SCOPE_IDENTITY() AS CODIGO"
        Set Rs = objConexion.CmConectado.Execute
        
        objFunciones.Espera (0.1)
        If Rs.RecordCount <> 0 Then
            InsertaExpediente = 0 & Rs!Codigo
        End If
    End If
    Set objConexion = Nothing
    Set Rs = Nothing
    
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    Set Rs = Nothing
    MostrarError Err, strModulo, "InsertaExpediente"
    
End Function

Function BuscaEscrito(bytAccion As Byte, Optional intIDExpediente As Integer, _
    Optional strEscritoNumero As Integer, _
    Optional strEscritoLetra As String) As Boolean
    On Error GoTo ControlErrores
    BuscaEscrito = False
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    
    strSql = objFunciones.Parametros("SELECT Documento.codigo AS codigo " & _
    "FROM Documento WHERE Documento.idexpediente = ? " & _
    "AND Documento.escritonumero = '?' AND Documento.escritoletra = '?' " & _
    "ORDER BY Documento.escritonumero DESC, Documento.escritoletra DESC ", intIDExpediente, strEscritoNumero, strEscritoLetra)
    
    Set Rs = objConexion.Consulta(strSql)
    
    If bytAccion = 1 And Rs.RecordCount > 0 Then
        BuscaEscrito = True
    ElseIf bytAccion = 2 And Rs.RecordCount > 1 Then
        BuscaEscrito = True
    End If
    
    Set objConexion = Nothing
    Set Rs = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    Set Rs = Nothing
    MostrarError Err, strModulo, "BuscaEscrito"
End Function
Public Sub HistoriaEscrito(drg As DataGrid, intCodigo As Double)
    
    
    strSql = "SELECT Movimiento.fechaenvio AS fechaenvio, T1.sigla AS areaenvio, " & _
    "P1.nombre + ' ' + P1.apellidop + ' ' + P1.apellidom AS responsableenvio, " & _
    "CASE WHEN Movimiento.idestado < = 0 THEN 'NUEVO' ELSE Estado.nombre END AS Estado, " & _
    "Movimiento.fecharecepcion AS fecharecepcion, T2.sigla AS arearecepciona, " & _
    "P2.nombre + ' ' + P2.apellidop + ' ' + P2.apellidom AS responsablerecepcion, Movimiento.nota AS nota " & _
    "FROM Movimiento " & _
    "LEFT JOIN Personal AS P1 ON Movimiento.idenvio = P1.codigo " & _
    "LEFT JOIN TipoArea AS T1 ON Movimiento.idareaenvio = T1.codigo " & _
    "LEFT JOIN Personal AS P2 ON Movimiento.idrecepciona = P2.codigo " & _
    "LEFT JOIN TipoArea AS T2 ON Movimiento.idarearecepciona = T2.codigo " & _
    "LEFT JOIN Estado ON Movimiento.idestado = Estado.codigo " & _
    "WHERE Movimiento.iddocumento = " & intCodigo & " ORDER BY Movimiento.codigo "
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    
    Set drg.DataSource = Rs
    drg.Columns(0).Width = 1700
    drg.Columns(0).Caption = "Fecha Envio"
    drg.Columns(1).Width = 500
    drg.Columns(1).Caption = "Area"
    drg.Columns(2).Width = 2200
    drg.Columns(2).Caption = "Responsable Envio"
    drg.Columns(3).Width = 1000
    drg.Columns(3).Caption = "Estado"
    drg.Columns(4).Width = 1700
    drg.Columns(4).Caption = "Fecha Recepción"
    drg.Columns(5).Width = 500
    drg.Columns(5).Caption = "Area"
    drg.Columns(6).Width = 2200
    drg.Columns(6).Caption = "Responsable Recepción"
    drg.Columns(7).Width = 5000
    drg.Columns(7).Caption = "Nota"
    
    Set objConexion = Nothing
    
End Sub
Public Function EscritosDelVinculo(intIDTipo As Integer, intExpediente As Integer, strAno As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    strSql = "SELECT Expediente.codigo AS codigo, " & _
    "TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(4), Expediente.expediente) + '-' + Expediente.año AS Expediente, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "Expediente.idambito As idambito, Expediente.idprocedencia AS idprocedencia,  " & _
    "Ubigeo.region AS region, Ubigeo.provincia AS provincia, " & _
    "Ubigeo.distrito AS distrito, " & _
    "Ubigeo.ubiregion AS idregion, Ubigeo.ubiprovincia AS idprovincia, " & _
    "Ubigeo.ubidistrito AS iddistrito, Expediente.idmateria AS idmateria, TipoMateria.nombre As materia, " & _
    "Documento.recurrente As recurrente, Documento.cargo As Cargo, Documento.codigo As idescrito " & _
    "FROM Documento " & _
    "Left Join Expediente On Documento.idexpediente = Expediente.codigo " & _
    "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "WHERE Expediente.idtipo = ? And Expediente.expediente = '?' And Expediente.año = '?' "
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Set EscritosDelVinculo = objConexion.Consulta( _
    objFunciones.Parametros(strSql, intIDTipo, intExpediente, strAno))
    
    Set objConexion = Nothing
    
    Exit Function
    
ControlErrores:
    
    Set objConexion = Nothing
    MostrarError Err, strModulo, "EscritosDelVinculo"
    
End Function

Public Function Escritos(intIDTipo As Integer, intExpediente As Integer, strAno As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    strSql = "SELECT Expediente.codigo AS codigo, " & _
    "TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(4), Expediente.expediente) + '-' + Expediente.año AS Expediente, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "Expediente.idprocedencia AS idprocedencia, Expediente.Ubigeo AS ubigeo, " & _
    "Expediente.idmateria AS idmateria, Expediente.idsubmateria AS idsubmateria, " & _
    "Documento.recurrente As recurrente, Documento.cargo As Cargo, Documento.codigo As idescrito " & _
    "FROM Documento " & _
    "Left Join Expediente On Documento.idexpediente = Expediente.codigo " & _
    "Left Join TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
    "WHERE Expediente.idtipo = ? And Expediente.expediente = '?' And Expediente.año = '?' "
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    Set Escritos = objConexion.Consulta( _
    objFunciones.Parametros(strSql, intIDTipo, intExpediente, strAno))
    
    Set objConexion = Nothing
    
    Exit Function
    
ControlErrores:
    
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Escritos"
    
End Function


Public Function ActualizaEstado(intCodigo As Integer, intIDEstado As Integer) As Integer
    On Error GoTo ControlErrores
    strSql = objFunciones.Parametros("UPDATE Documento SET idestadoescrito = ?  WHERE codigo = ? ", _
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

Public Function Elimina(intCodigo As Integer) As Integer
    
    On Error GoTo ControlErrores
    If MsgBox("¿Seguro(a) desea eliminar el Escrito del Expediente?", vbQuestion + 4) = 6 Then
        strSql = "DELETE FROM Documento WHERE CODIGO = " & intCodigo
        Dim objConexion As ClsConexion
        Set objConexion = New ClsConexion
        Elimina = objConexion.Actualizacion(strSql)
        Set objConexion = Nothing
    End If
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Elimina"
    
End Function
