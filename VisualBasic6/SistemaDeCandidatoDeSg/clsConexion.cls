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
Private Const varModulo = "clsConexion"

Private strHost As String
Private strConexionTD As String
Private strConexionPadron As String


Private strODBC As String

Function Consulta(varSql As String) As ADODB.Recordset

On Error GoTo ControlErrores
   Dim cmd As ADODB.Command
   Set cmd = New ADODB.Command

   Set cmd.ActiveConnection = Conexion
   cmd.CommandType = adCmdText
   
   cmd.CommandText = varSql
   cmd.CommandTimeout = 3
   Set Consulta = cmd.Execute
   Set cmd = Nothing
   
   Exit Function
ControlErrores:
   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
               "Descripcion " & Err.Description
   MsgBox ("No se puedo realizar la consulta, consulte a su administrador")
   Set cmd = Nothing
   
   
End Function
Function ConsultaPadron(varSql As String) As ADODB.Recordset

'On Error GoTo ControlErrores
'   Dim cmd As ADODB.Command
'   Set cmd = New ADODB.Command
'
'   Set cmd.ActiveConnection = strConexionPadron
'   cmd.CommandType = adCmdText
'
'   cmd.CommandText = varSql
'   cmd.CommandTimeout = 3
'   Set ConsultaSqlServer = cmd.Execute
'   Set cmd = Nothing
'
'   Exit Function
'ControlErrores:
'   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
'               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
'               "Descripcion " & Err.Description
'   MsgBox ("No se puedo realizar la consulta, consulte a su administrador")
'   Set cmd = Nothing
   
   
End Function

Function ConsultaCantidad(varSql As String) As Long

On Error GoTo ControlErrores
   Dim cmd As ADODB.Command, Rs As ADODB.Recordset

   Set cmd = New ADODB.Command
   Set Rs = New ADODB.Recordset
   
   Set cmd.ActiveConnection = Conexion
   cmd.CommandType = adCmdText
   
   cmd.CommandText = varSql
   Set Rs = cmd.Execute
   If Rs.RecordCount <> 0 Then
      ConsultaCantidad = Rs(0)
   End If
   
   Set cmd = Nothing
   Set Rs = Nothing
   Exit Function
   
ControlErrores:
   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
               "Descripcion " & Err.Description
   MsgBox ("No se puedo realizar la consulta, consulte a su administrador")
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
   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
               "Descripcion " & Err.Description
   MsgBox ("No se puedo realizar la actualización, consulte a su administrador")
   Set cmd = Nothing
   
   
End Function

Function Conexion() As ADODB.Connection
    On Error GoTo ControlErrores
       Dim Cn As ADODB.Connection
       Set Cn = New ADODB.Connection
           
       Cn.ConnectionString = strConexionTD
       Cn.Provider = "MSDataShape.1"
       Cn.CursorLocation = adUseClient
        
       Cn.Open
       Set Conexion = Cn
       Exit Function
ControlErrores:

       EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
       "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
       "Descripcion " & Err.Description
               
       MsgBox ("No se puedo realizar la conexion, consulte a su administrador")
       
End Function

Function ConexionPadron() As ADODB.Connection

'On Error GoTo ControlErrores
'   Dim Cn As ADODB.Connection
'   Set Cn = New ADODB.Connection
'   Cn.ConnectionString = strConexionPadron
'   Cn.Provider = "MSDataShape.1"
'   Cn.CursorLocation = adUseClient
'   Cn.CommandTimeout = 5
'   Cn.Open
'   Set ConexionSqlServer = Cn
'
'   Exit Function
'ControlErrores:
'
'   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
'               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
'               "Descripcion " & Err.Description
'
'   MsgBox ("No se puedo realizar la conexion, consulte a su administrador")
'
End Function

'Function ConsultaPadron(varSql As String) As ADODB.Recordset
'
'On Error GoTo ControlErrores
'   Dim cmd As ADODB.Command
'   Set cmd = New ADODB.Command
'
'   Set cmd.ActiveConnection = ConexionPadron
'   cmd.CommandType = adCmdText
'
'   cmd.CommandText = varSql
'   Set ConsultaPadron = cmd.Execute
'   Set cmd = Nothing
'
'   Exit Function
'ControlErrores:
'   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
'               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
'               "Descripcion " & Err.Description
'   MsgBox ("No se puedo realizar la consulta, consulte a su administrador")
'   Set cmd = Nothing
'   Err.Raise 1000
'
'End Function
'Function ActualizacionPadron(varSql As String) As Integer
'   Dim Cn As ADODB.Connection, cmd As ADODB.Command
'
'   Set Cn = New ADODB.Connection
'   Set cmd = New ADODB.Command
'
'   Cn.ConnectionString = varConexionPadron
'   Cn.Provider = "MSDataShape.1"
'   Cn.CursorLocation = adUseClient
'   Cn.Open
'   Set cmd.ActiveConnection = Cn
'   cmd.CommandType = adCmdText
'
'   cmd.CommandText = varSql
'   cmd.Execute (ActualizacionPadron)
'
'   Set Cn = Nothing
'   Set cmd = Nothing
'End Function

'Function ConexionPadron() As ADODB.Connection
'
'On Error GoTo ControlErrores
'   Dim Cn As ADODB.Connection
'   Set Cn = New ADODB.Connection
'
'   Cn.ConnectionString = varConexion_Padron(Glo.CodigoConexion)
'   Cn.Provider = "MSDataShape.1"
'   Cn.CursorLocation = adUseClient
'   Cn.ConnectionTimeout = 4
'   Cn.Open
'   Set ConexionPadron = Cn
'   Exit Function
'ControlErrores:
'
'   EnviaCorreo "Estadistica", "Errores ocurridos", "Proveedor : " & Err.Source & vbCrLf & _
'               "Numero del error " & Err.Number & ", ID del error " & Err.LastDllError & vbCrLf & _
'               "Descripcion " & Err.Description
'
'   MsgBox ("No se puedo realizar la conexion, consulte a su administrador")
'   Err.Raise 1000
'
'End Function


'Public Sub Excel(varSql As String)
'  Dim LoExcel As Object, Libro As Object
'
'  Set LoExcel = CreateObject("Excel.Application")
'  Set Libro = LoExcel.Workbooks.Add
'
'  With Libro.ActiveSheet.QueryTables.Add(Connection:=varODBC(Glo.CodigoConexion), _
'       Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=varSql)
'      .Refresh
'  End With
'
'  LoExcel.Visible = True
'  LoExcel.ActiveWorkbook.Activate
''  '''''''''''''''''''''''''''''''''''
''  Loexcel.ActiveWorkbook.SaveAs FileName:= _
''        "C:\werwerwerwe.xls", FileFormat:=xlNormal, Password:="", WriteResPassword:="", _
''        ReadOnlyRecommended:=False, CreateBackup:=False
''
''  frmSendMail.txtHost.Text = "192.168.1.13"
'
'
'
'End Sub
'Public Sub ExcelPadron(varSql As String)
'  Dim Loexcel As Object, Libro As Object
'
'  Set Loexcel = CreateObject("Excel.Application")
'  Set Libro = Loexcel.Workbooks.Add
'
'  With Libro.ActiveSheet.QueryTables.Add(Connection:=varODBC_Padron(Glo.CodigoConexion), _
'       Destination:=Libro.ActiveSheet.Cells(1, 1), Sql:=varSql)
'      .Refresh
'  End With
'
'  Loexcel.Visible = True
'  Loexcel.ActiveWorkbook.Activate
'
'
'End Sub

'Public Function GetList(ByVal FN As String, ByVal JP As String, ByVal L1 As String, ByVal L2 As String) As ADODB.Recordset
'    On Error GoTo errorHandler
'    If FN = "T" Then FN = "%"
'    If JP = "T" Then JP = "%"
'     Set GetList = RunSPReturnRS("HUB_List", _
'                Array("@FN", adVarChar, 6, FN), _
'                Array("@JP", adVarChar, 6, JP), _
'                Array("@LIMITE1", adVarChar, 1, L1), _
'                Array("@LIMITE2", adVarChar, 1, L2) _
'                )
'    CtxSetComplete
'    Exit Function
'errorHandler:
'    CtxRaiseError g_modName, "GetList"
'End Function
'Private Sub Parametros(ByRef Cmd As ADODB.Command, ParamArray varPr() As Variant)
'    Dim varP As Variant
'    varP = varPr(0)
'    Dim i As Integer
'    For i = LBound(varP) To UBound(varP)
'        Cmd.Parameters.Append Cmd.CreateParameter(varP(i)(0), varP(i)(1), adParamInput, varP(i)(2), varP(i)(3))
'    Next i
'End Sub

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

  strConexionTD = "Provider=SQLOLEDB.1;User ID=secretaria;Password=secretariaqaz;" & _
  "Persist Security Info=True;User ID=secretaria;Initial " & _
  "Catalog=BaseSecretaria;Data Source=192.168.1.15"
    
  strConexionPadron = "Data Provider=SQLOLEDB.1;Persist Security Info=False; " & _
        "User ID=secretaria; Password= secretariaqaz; Initial Catalog=BaseSecretaria; " & _
        "Data Source=SERVANTIV\DISPENSA"
    
  strODBC = "ODBC;DRIVER={Microsoft ODBC for Oracle};UID=dispensa;PWD=dispensa;SERVER=opint.jne.gob.pe;"
    
  'strHost = Glo.Host
  
  Set objFunciones = New ClsFunciones
  
  
  
End Sub
Public Sub EnviaCorreo(varTipo As String, varAsunto As String, _
                       varMensaje As String)
                      
'         If (Trim(Glo.Correo1) = "" Or Trim(Glo.Nombre1) = "") = True Then
'             Exit Sub
'         End If
'
'        With frmSendMail
'             .txtHost = Glo.Host
'             .txtSenderName = varTipo & "(" & Glo.Personal & ")"
'             .txtSender = "dispensa@jne.gob.pe"
'             .txtRecipientName = Glo.Nombre1
'             .txtRecipient = Glo.Correo1
'
'             .txtReplyToName = Glo.Nombre2
'             .txtReplyTo = Glo.Correo2
'
'             .txtSubject = varAsunto
'             .txtMessage = varMensaje
'
'             .Show
'             .Visible = False
'             .Acepto
'        End With
'        objFunciones.Espera (1)
'        Unload frmSendMail
'        Set frmSendMail = Nothing
        
End Sub

Private Sub Class_Terminate()
 Set objFunciones = Nothing
End Sub



