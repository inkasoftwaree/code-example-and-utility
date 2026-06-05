VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsVinculo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String
Private Const strModulo As String = "BuscaDocumento"
Private objFunciones As ClsFunciones
Public Function BuscaDocumento(intCodigo As Integer) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    Dim strCriterio As String
    
    strSql = "SELECT Documento.codigo AS idescrito, Documento.idexpediente AS idexpediente, " & _
    "CASE WHEN TipoExpediente.expediente = '1' THEN TipoExpediente.sigla + '-' + REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) + '-' + Expediente.año ELSE TipoExpediente.nombre END AS Expediente, " & _
    "TipoMateria.nombre AS materia, " & _
    "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
    "Documento.escritoletra AS escritoletra, " & _
    "Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito " & _
    "FROM Documento " & _
    "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
    "Left Join TipoExpediente On Expediente.idtipo =  TipoExpediente.codigo " & _
    "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
    "WHERE Documento.codigo = " & intCodigo
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set BuscaDocumento = objConexion.Consulta(strSql)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "BuscaDocumento"
    
End Function

Public Function VinculaDocumento(intCodigoDocumento As Integer, _
    intCodigoExpediente As Integer, _
    intEscritoNumero As Integer, _
    strEscritoLetra As String) As Boolean
    
    On Error GoTo ControlErrores
    VinculaDocumento = False
    
    Dim strCriterio As String, Rs As ADODB.Recordset, objConexion As ClsConexion
    Set objConexion = New ClsConexion
    
    strSql = objFunciones.Parametros("SELECT codigo From Documento " & _
    "Where Documento.idexpediente = ? " & _
    "And Documento.escritonumero = '?' And  Documento.escritoletra = '?' ", _
    intCodigoExpediente, intEscritoNumero, strEscritoLetra)
    
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount = 0 Then
        strSql = objFunciones.Parametros("Update Documento Set idexpediente = ?, " & _
        "escritonumero = '?', escritoletra = '?' Where codigo = ? ", _
        intCodigoExpediente, intEscritoNumero, strEscritoLetra, intCodigoDocumento)
        objConexion.Actualizacion (strSql)
        VinculaDocumento = True
    Else
        MsgBox ("Numero de Escrito ya existe en el Expediente")
    End If
    
    If VinculaDocumento = True Then
        strSql = objFunciones.Parametros("SELECT Count(codigo) From Documento " & _
        "Where Documento.idexpediente = ? ", intCodigoExpediente)
        Set Rs = objConexion.Consulta(strSql)
        If Rs.RecordCount = 0 Then
            strSql = objFunciones.Parametros("Delete From Expediente " & _
            "Where codigo = ? ", intCodigoExpediente)
            objConexion.Actualizacion (strSql)
        End If
    End If
    
    
    Set objConexion = Nothing
    Set Rs = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    Set Rs = Nothing
    VinculaDocumento = False
    MostrarError Err, strModulo, "VinculaDocumento"
    
End Function

Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub
