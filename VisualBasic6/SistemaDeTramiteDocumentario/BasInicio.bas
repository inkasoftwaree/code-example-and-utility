Attribute VB_Name = "BasInicio"
Option Explicit
'Declaracion de Variables ADO
Public Cn1 As New ADODB.Connection 'Conexion a la base datos Documento
Public cmd As New ADODB.Command 'Para hacer actualizaciones
Public Rs1A As New ADODB.Recordset
Public Rs1B As New ADODB.Recordset
Public Rs1C As New ADODB.Recordset

Public Rs1 As New ADODB.Recordset
Public Rs2 As New ADODB.Recordset
Public RsA As New ADODB.Recordset
Public RsB As New ADODB.Recordset
Public RsC As New ADODB.Recordset 'Consultas rapidas
Public RShape As New ADODB.Recordset ' Consultas para reportes

Public Cn2 As New ADODB.Connection 'Conexion a la base de datos Padron
Public RsPadron As New ADODB.Recordset 'Consultas a la base de datos Padron

Public Sub Cerrar()
  On Error Resume Next
     If Rs1.State = adStateOpen Then Rs1.Close: Rs1.Filter = adFilterNone
     If Rs2.State = adStateOpen Then Rs2.Close: Rs2.Filter = adFilterNone
     If RShape.State = adStateOpen Then RShape.Close
     
     If RsA.State = adStateOpen Then RsA.Close: RsA.Filter = adFilterNone
     If RsC.State = adStateOpen Then RsC.Close: RsC.Filter = adFilterNone
     If RsB.State = adStateOpen Then RsB.Close: RsB.Filter = adFilterNone
 On Error GoTo 0
End Sub

Public Sub Destruir()
    If Cn1.State = adStateOpen Then Cn1.Close
    Set Cn1 = Nothing: Set cmd = Nothing: Set Rs1 = Nothing
    Set Rs2 = Nothing: Set RsC = Nothing: Set RShape = Nothing
    Set RsB = Nothing: Set RsA = Nothing
    'Unload Glo
    'Unload TConsulta
    'Unload TCriterio
End Sub
Public Sub BorrarTemp()
 On Error Resume Next
  Kill (App.Path & "\*.TMP") 'borra ARCHIVOS TEMPORALES
 On Error GoTo 0
End Sub

Public Sub PBuscaPadron(sCriterio As String)
  If Cn2.State = adStateClosed Then Exit Sub
     If RsPadron.State = adStateOpen Then RsPadron.Close
     sSql = "SELECT nombre AS Nombre, apepat AS paterno, apemat AS materno, " & _
     "numdle AS le,  CASE WHEN codsex = '1' THEN 'Masculino' ELSE 'Femenino' END AS sexo, " & _
     "Ubigeo.nomdpt AS departamento, Ubigeo.nompro AS provincia, Ubigeo.nomdis AS distrito, " & _
     "CONVERT ( datetime , fecnac,103) AS nacimiento " & _
     "FROM Padron,Ubigeo WHERE  numdle <> '4' AND Padron.coddep = Ubigeo.coddep AND " & _
     "Padron.codpro = Ubigeo.codpro AND Padron.coddis = Ubigeo.coddis ? "
     RsPadron.Source = SQLParams(sSql, sCriterio)
     RsPadron.Open
  
End Sub

