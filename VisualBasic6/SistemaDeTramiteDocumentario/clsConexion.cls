VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsConexion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private objFunciones As ClsFunciones
Private Const strModulo As String = "clsConexion"
Private strHost As String
Public CmConectado As ADODB.Command

Public Sub EjecutarConectados()
    
    On Error GoTo ControlErrores
    
    Set CmConectado = New ADODB.Command
    
    Set CmConectado.ActiveConnection = Conexion
    CmConectado.CommandType = adCmdText
    CmConectado.CommandTimeout = 3
    Exit Sub
    
ControlErrores:
    MostrarError Err, strModulo, "Consulta"
End Sub

Function Consulta(strSql As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    
    Dim cmd As ADODB.Command, Rs As ADODB.Recordset
    Set cmd = New ADODB.Command
    Set Rs = New ADODB.Recordset
    
    Set cmd.ActiveConnection = Conexion
    cmd.CommandType = adCmdText
    cmd.CommandText = strSql
    'cmd.CommandTimeout = 3
    Rs.CursorLocation = adUseClient
    Rs.CursorType = adOpenForwardOnly
    Rs.LockType = adLockReadOnly
    
    Set Rs.Source = cmd
    Rs.Open
    
    Set cmd.ActiveConnection = Nothing
    Set cmd = Nothing
    Set Rs.ActiveConnection = Nothing
    Set Consulta = Rs
    Set Rs = Nothing
    Exit Function
    
ControlErrores:
    
    Set cmd = Nothing
    Set Rs = Nothing
    MostrarError Err, strModulo, "Consulta"
    
    
    
End Function

Function ConsultaCantidad(strSql As String) As Integer
    
    On Error GoTo ControlErrores
    
    Dim cmd As ADODB.Command, Rs As ADODB.Recordset
    
    Set cmd = New ADODB.Command
    Set Rs = New ADODB.Recordset
    
    Set cmd.ActiveConnection = Conexion
    cmd.CommandType = adCmdText
    
    cmd.CommandText = strSql
    Set Rs = cmd.Execute
    If Rs.RecordCount <> 0 Then
        ConsultaCantidad = Rs(0)
    End If
    
    Set cmd = Nothing
    Set Rs = Nothing
    Exit Function
    
ControlErrores:
    
    MostrarError Err, strModulo, "ConsultaCantidad"
    Set cmd = Nothing
    Set Rs = Nothing
    
End Function

Function Actualizacion(strSql As String) As Integer
    
    
    On Error GoTo ControlErrores
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    
    Set cmd.ActiveConnection = Conexion
    cmd.CommandType = adCmdText
    cmd.CommandText = strSql
    cmd.Execute Actualizacion, , ADODB.adExecuteNoRecords
    Set cmd = Nothing
    Exit Function
    
ControlErrores:
    
    MostrarError Err, strModulo, "Actualizacion"
    Set cmd = Nothing
    
End Function

Public Function Conexion() As ADODB.Connection
    
    On Error GoTo ControlErrores
    Dim Cn As ADODB.Connection
    Set Cn = New ADODB.Connection
    
    Cn.ConnectionString = CadenaConexion
    Cn.Provider = "MSDataShape.1"
    Cn.CursorLocation = adUseClient
    
    Cn.Open
    Set Conexion = Cn
    'Set Cn = Nothing
    Exit Function
ControlErrores:
    
    Set Cn = Nothing
    MostrarError Err, strModulo, "Conexion"
    
End Function
Public Sub Excel(strSql As String)
    Dim LoExcel As Object, Libro As Object
    
    Set LoExcel = CreateObject("Excel.Application")
    Set Libro = LoExcel.Workbooks.Add
    
    With Libro.ActiveSheet.QueryTables.Add(Connection:=CandenaConexionTDODBC, _
        Destination:=Libro.ActiveSheet.Cells(1, 1), SQL:=strSql)
        .Refresh
    End With
    
    LoExcel.Visible = True
    LoExcel.ActiveWorkbook.Activate
    '  '''''''''''''''''''''''''''''''''''
    '  Loexcel.ActiveWorkbook.SaveAs FileName:= _
    '        "C:\werwerwerwe.xls", FileFormat:=xlNormal, Password:="", WriteResPassword:="", _
    '        ReadOnlyRecommended:=False, CreateBackup:=False
    '
    '  frmSendMail.txtHost.Text = "192.168.1.13"
    
    
    
End Sub
'Function EjecutaActualizacion(ByVal varSP As String, ParamArray varP() As Variant)
'    On Error GoTo ControlErrores
'
'    ' Create the ADO objects
'    Dim Cmd As ADODB.Command
'    Set Cmd = New ADODB.Command
'
'    ' Init the ADO objects & the stored proc parameters
'    Cmd.ActiveConnection = Conexion
'    Cmd.CommandText = varSP
'    Cmd.CommandType = adCmdStoredProc
'    Parametros Cmd, varP
'
'    ' Execute the query without returning a recordset
'    Cmd.Execute , , ADODB.adExecuteNoRecords
'
'    ' Cleanup and return nothing
'    Set Cmd.ActiveConnection = Nothing
'    Set Cmd = Nothing
'    Exit Function
'
'ControlErrores:
'    Set Cmd = Nothing
'    RaiseError varModulo, "EjecutaActualizacion(" & varSP & ", ...)"
'End Function
'Function EjecutaConsulta(ByVal varSP As String, ByRef dblValorRetorno, ParamArray varP() As Variant) As ADODB.Recordset
'    On Error GoTo ControlErrores
'    ' Create the ADO objects
'    Dim Rs As ADODB.Recordset, Cmd As ADODB.Command
'    Set Rs = New ADODB.Recordset
'    Set Cmd = New ADODB.Command
'    ' Init the ADO objects  & the stored proc parameters
'    Cmd.ActiveConnection = Conexion
'    Cmd.CommandText = varSP
'    Cmd.CommandType = adCmdStoredProc
'    Parametros Cmd, varP
'   ' Assume the last parameter is outgoing and named @retval (specific for FMStocks)
'    Cmd.Parameters.Append Cmd.CreateParameter("@RETVAL", adDouble, adParamOutput, 9)
'    ' Execute the query for readonly
'    Rs.CursorLocation = adUseClient
'    Rs.Open Cmd, , adOpenForwardOnly, adLockReadOnly
'    dblValorRetorno = Cmd.Parameters("@RETVAL").Value
'    ' Disconnect the recordset
'    Set Cmd.ActiveConnection = Nothing
'    Set Cmd = Nothing
'    Set Rs.ActiveConnection = Nothing
'    ' Return the resultant recordset
'    Set EjecutaConsulta = Rs
'    Exit Function
'ControlErrores:
'    MsgBox Err.Description
'    Set Rs = Nothing
'    Set Cmd = Nothing
'    RaiseError  varModulo, "EjecutaConsulta(" & varSP & ", ...)"
'End Function

Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
    Set CmConectado = Nothing
End Sub

Public Function CadenaConexion() As String
    CadenaConexion = "Data Provider=SQLOLEDB.1;Persist Security Info=False; User ID=td2005; Password=tv2005 ; Initial Catalog=td; Data Source=JNESRVDESA\DBINTRANET"
End Function


Public Function CandenaConexionTDODBC() As String
    CandenaConexionTDODBC = "ODBC;DRIVER={Oracle in OraHome90};" & _
    "SERVER=OPINT.DOMINTERN0JNE.LOCAL;UID=dispensa;PWD=dispensa;" & _
    "DBQ=OPINT.DOMINTERN0JNE.LOCAL;"
    'strODBC = "ODBC;DRIVER={Microsoft ODBC for Oracle};UID=dispensa;PWD=dispensa;SERVER=opint.jne.gob.pe;"
End Function

