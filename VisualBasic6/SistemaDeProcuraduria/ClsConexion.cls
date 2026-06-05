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
Private Const strModulo = "clsConexion"

Private Function CadenaConexion() As String
   On Error GoTo ControlErrores
    Dim ObjFunciones As ClsFunciones
    Set ObjFunciones = New ClsFunciones
    Dim tx_DataSource As String, tx_UserID As String, tx_Password As String
    'Default parametros de conexion
    tx_DataSource = "BDSPROD2"
    tx_UserID = "migrasql"
    tx_Password = "servantinvnew"
    tx_DataSource = ObjFunciones.f_Leer_Archivo_Ini("Conexion", "DataSource", "Conexion")
    tx_UserID = ObjFunciones.f_Leer_Archivo_Ini("Conexion", "Usuario", "Conexion")
    tx_Password = ObjFunciones.f_Leer_Archivo_Ini("Conexion", "Password", "Conexion")
    CadenaConexion = "Data Provider=MSDAORA.1;Password=" & tx_Password & "; User ID=" & tx_UserID & "; Data Source=" & tx_DataSource & "; Persist Security Info=True"
    Set ObjFunciones = Nothing
    Exit Function
ControlErrores:
    ObjFunciones = Nothing
    MostrarError Err, strModulo, "Tablas"
    'strConexion = "Data Provider=MSDAORA.1;Password=dispensa;User ID=dispensa; Data Source=opint;Persist Security Info=True"
    'CadenaConexion = "Provider=MSDAORA.1;Password=servantinvnew;
    'User ID=migrasql;Data Source=BDSPROD2.DOMINTERN0JNE.LOCAL;Persist Security Info=False"
End Function

Function Consulta(strSQL As String) As ADODB.Recordset
    
    On Error GoTo ControlErrores
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    
    Set cmd.ActiveConnection = Conexion
    cmd.CommandType = adCmdText
    
    cmd.CommandText = strSQL
    cmd.CommandTimeout = 3
    Set Consulta = cmd.Execute
    Set cmd = Nothing
    
    Exit Function
ControlErrores:
    Set cmd = Nothing
    MostrarError Err, strModulo, "Consulta", strSQL
    
End Function

Function ConsultaCantidad(strSQL As String) As Integer
    
    On Error GoTo ControlErrores
    Dim cmd As ADODB.Command, Rs As ADODB.Recordset
    
    Set cmd = New ADODB.Command
    Set Rs = New ADODB.Recordset
    
    Set cmd.ActiveConnection = Conexion
    cmd.CommandType = adCmdText
    
    cmd.CommandText = strSQL
    Set Rs = cmd.Execute
    If Rs.RecordCount <> 0 Then
        ConsultaCantidad = Rs(0)
    End If
    
    Set cmd = Nothing
    Set Rs = Nothing
    Exit Function
ControlErrores:
    Set cmd = Nothing
    Set Rs = Nothing
    MostrarError Err, strModulo, "ConsultaCantidad", strSQL
    
End Function

Function Actualizacion(strSQL As String) As Integer
    On Error GoTo ControlErrores
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    
    Set cmd.ActiveConnection = Conexion
    cmd.CommandType = adCmdText
    cmd.CommandText = strSQL
    cmd.Execute Actualizacion, , ADODB.adExecuteNoRecords
    
    cmd.CommandText = "commit"
    cmd.Execute
    
    Set cmd = Nothing
    Exit Function
ControlErrores:
    Set cmd = Nothing
    MostrarError Err, strModulo, "Actualizacion", strSQL
End Function

Function Conexion() As ADODB.Connection
    On Error GoTo ControlErrores
    Dim Cn As ADODB.Connection
    Set Cn = New ADODB.Connection
    
    Cn.ConnectionString = CadenaConexion
    Cn.Provider = "MSDataShape.1"
    Cn.CursorLocation = adUseClient
    Cn.Open
    Set Conexion = Cn
    Set Cn = Nothing
    Exit Function
ControlErrores:
    Set Cn = Nothing
    MostrarError Err, strModulo, "Conexion", "Es la conexion"
End Function

Public Sub ExcelRecordset(Rs As ADODB.Recordset)
    
    Dim Loexcel As Object, Libro As Object
    Set Loexcel = CreateObject("Excel.Application")
    Set Libro = Loexcel.Workbooks.Add
    With Libro.ActiveSheet.QueryTables.Add(Connection:=Rs, _
        Destination:=Libro.ActiveSheet.Cells(1, 1))
        .Refresh
    End With
    Loexcel.Visible = True
    Loexcel.ActiveWorkbook.Activate
    
End Sub
