Attribute VB_Name = "BasInicio"
Option Explicit
Public Sub Conectar() '3.51"
  Dim Ruta As String
  'On Error Resume Next
  
  Cn1.Provider = "MSDataShape.1"
          
  'Cn1.ConnectionString = "Data Provider=SQLOLEDB.1;Integrated " & _
  "Security=SSPI;Persist Security Info=False;Initial Catalog=BaseSecretaria; " & _
  "Data Source=pentium "
                
  'Cn1.ConnectionString = "Data Provider=SQLOLEDB.1;Persist Security Info=False; " & _
  "User ID=secretaria; Password= secretariaqaz; Initial Catalog=BaseSecretaria; " & _
  "Data Source=SERVANTIV\DISPENSA"
  
  'Cn1.ConnectionString = "Data Provider=SQLOLEDB.1;Integrated " & _
  "Security=SSPI;Persist Security Info=False;" & _
  "User ID=secretaria; Password=secretariaqaz; Initial Catalog=BaseSecretaria;" & _
  "Data Source=192.168.1.15"
  
  Cn1.ConnectionString = "Data Provider=SQLOLEDB.1;User ID=secretaria;Password=secretariaqaz;" & _
  "Persist Security Info=True;User ID=secretaria;Initial " & _
  "Catalog=BaseSecretaria;Data Source=192.168.1.15"
  
  Cn1.Open
  
  If Err Then
     MsgBox ("No se puede hacer conexion con la Base de Datos")
     Err.Clear
     End
  End If
    
  Set cmd.ActiveConnection = Cn1
  cmd.CommandType = adCmdText
                                   
  Rs1.CursorLocation = adUseClient
  Rs1.CursorType = adOpenStatic
  Rs1.LockType = adLockReadOnly
  Rs1.ActiveConnection = Cn1
                                        
  Rs2.CursorLocation = adUseClient
  Rs2.CursorType = adOpenStatic
  Rs2.LockType = adLockReadOnly
  Rs2.ActiveConnection = Cn1
                                       
  RsC.CursorLocation = adUseClient
  RsC.CursorType = adOpenStatic
  RsC.LockType = adLockReadOnly
  RsC.ActiveConnection = Cn1
  
  RShape.CursorLocation = adUseClient
  RShape.CursorType = adOpenStatic
  RShape.LockType = adLockReadOnly
  RShape.ActiveConnection = Cn1
  
  RsA.CursorLocation = adUseClient
  RsA.CursorType = adOpenStatic
  RsA.LockType = adLockReadOnly
  RsA.ActiveConnection = Cn1
  
  RsB.CursorLocation = adUseClient
  RsB.CursorType = adOpenStatic
  RsB.LockType = adLockReadOnly
  RsB.ActiveConnection = Cn1
  
On Error GoTo 0
End Sub

Public Sub PProceso()

  If RsC.State = adStateOpen Then RsC.Close
  sSql = "SELECT Entidad.nombre AS nombre , area, email, web, rutaimagen, idestadoelecto, " & _
  "TipoEstadoElecto.nombre AS EstadoElecto " & _
  "FROM Entidad LEFT JOIN TipoEstadoElecto ON Entidad.idestadoelecto = TipoEstadoElecto.codigo "
  RsC.Source = sSql: RsC.Open
  If RsC.RecordCount <> 0 Then
     Glo.ENTIDAD = "" & RsC!Nombre
     Glo.AREA = "" & RsC!AREA
     Glo.WEB = "" & RsC!WEB
     Glo.EMAIL = "" & RsC!EMAIL
     Glo.RUTAIMAGEN = "" & RsC!RUTAIMAGEN
     Glo.IDESTADOELECTO = 0 & RsC!IDESTADOELECTO
     Glo.ESTADOELECTO = " " & RsC!ESTADOELECTO
  End If
  RsC.Close
  FrmPrincipal.Caption = "Registros de Organizaciones Politicas y Listas de Candidatos"
  FrmPrincipal.LblProceso.Caption = Glo.TIPOPROCESO
  
End Sub
Public Sub DboTablas()

    'If Tabla = 0 Then sSql = CREATE TABLE #MyTempTable (cola INT PRIMARY KEY
     'If Tabla = 1 Then sSql = "SELECT * INTO #PlanillaCobranza FROM PlanillaCobranza WHERE CODIGO = 0"
     'If Tabla = 2 Then sSql = "SELECT * INTO #ComprasDetalle FROM ComprasDetalle WHERE CODIGO = 0"
     ' If Tabla = 0 Then sSql = "DROP TABLE #VentaDetalle"
     'If Tabla = 1 Then sSql = "DROP TABLE #PlanillaCobranza"
     'If Tabla = 2 Then sSql = "DROP TABLE #ComprasDetalle"
 '  Cmd.CommandText = sSql
  'Cmd.Execute
End Sub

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
End Sub
Public Sub BorrarTemp()
 On Error Resume Next
  Kill (App.Path & "\*.TMP") 'borra ARCHIVOS TEMPORALES
 On Error GoTo 0
End Sub
Public Function PConectaPadron(Estado As Boolean) As Boolean

  On Error Resume Next
  PConectaPadron = True
  If Estado = True Then
     'Cn2.ConnectionString = "Provider=SQLOLEDB.1;Integrated " & _
     "Security=SSPI;Persist Security Info=False;Initial Catalog=Padron; " & _
     "Data Source=pentium "
  
     Cn2.ConnectionString = "Provider=SQLOLEDB.1;Persist Security Info=False;User " & _
     "ID=secretaria;Password= secretariaqaz;Initial Catalog=Padron;Data Source=SERVANTIV\DISPENSA"
     Cn2.Open
  
     RsPadron.CursorLocation = adUseClient
     RsPadron.CursorType = adOpenStatic
     RsPadron.LockType = adLockReadOnly
     RsPadron.ActiveConnection = Cn2
   ElseIf Estado = False Then
     If Cn2.State = adStateOpen Then Cn2.Close
     If RsPadron.State = adStateOpen Then RsPadron.Close
  End If
  If Err Then
     MsgBox ("No se puede hacer conexion con la Base de Datos <Padron>")
     PConectaPadron = False
     Err.Clear
  End If
  On Error GoTo 0
  
End Function
Public Sub MostrarError(lngError As ErrObject, strModulo As String, strFuncion As String, Optional strDetalle As String = "")  ' As Error

    Dim strTexto As String
    strTexto = "Ubicación: " & strModulo & "." & strFuncion & Chr(10) + Chr(13) & _
    "Origen: " & lngError.Source & Chr(10) + Chr(13) & _
    "Número de Error: " & lngError.Number & Chr(10) + Chr(13) & _
    "Descripción: " & lngError.Description & Chr(10) + Chr(13) & _
    "Detalle: " & Chr(10) + Chr(13) & _
    strDetalle
    
    'EnviaCorreo TUsuario.NombreCompleto, "Error", strTexto
    
    MsgBox (strTexto)
    
    Err.Clear
    
End Sub

