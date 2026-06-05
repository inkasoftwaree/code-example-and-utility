VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 2  'vbComplexBound
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo = "clsUsuario"
'Private cUsuario As Collection
Private cArea As Collection, cSubArea As Collection
Private strSQL As String

Public Function Usuarios() As ADODB.Recordset
    On Error GoTo ControlErrores
    
    Dim objConexion As clsConexionUsuario
    Set objConexion = New clsConexionUsuario
    
    strSQL = "Select codigo as codigo, " & _
    "nombre || ' ' || apellidop || ' ' || apellidom As nombre " & _
    "From Personal "
    
    Set Usuarios = objConexion.Consulta(strSQL)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Usuarios"
End Function

Public Function Area() As ADODB.Recordset
    On Error GoTo ControlErrores
    
    Dim objConexion As clsConexionUsuario
    Set objConexion = New clsConexionUsuario
    
    strSQL = "Select codigo as codigo, nombre As nombre " & _
    "From Area "
    
    Set Area = objConexion.Consulta(strSQL)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Area"
End Function

Public Function SubArea() As ADODB.Recordset
    On Error GoTo ControlErrores
    
    Dim objConexion As clsConexionUsuario
    Set objConexion = New clsConexionUsuario
    
    strSQL = "Select codigo as codigo, nombre As nombre " & _
    "From SubArea "
    
    Set SubArea = objConexion.Consulta(strSQL)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "SubArea"
End Function

Public Sub CargaUsuario()
    Set cUsuario = New Collection
    Dim rs As ADODB.Recordset, I As Integer
    Set rs = Usuarios
    If rs.RecordCount <> 0 Then
        rs.MoveFirst
        For I = 0 To rs.RecordCount - 1
            cUsuario.Add "" & rs!Nombre, CStr(I)
            rs.MoveNext
        Next I
    End If
End Sub

Public Sub CargaArea()
    Set cArea = New Collection
    Dim rs As ADODB.Recordset, I As Integer
    Set rs = Area
    If rs.RecordCount <> 0 Then
        rs.MoveFirst
        For I = 0 To rs.RecordCount - 1
            cArea.Add "" & rs!Nombre, CStr(I)
            rs.MoveNext
        Next I
    End If
End Sub

Public Sub CargaSubArea()
    Set cSubArea = New Collection
    Dim rs As ADODB.Recordset, I As Integer
    Set rs = SubArea
    If rs.RecordCount <> 0 Then
        rs.MoveFirst
        For I = 0 To rs.RecordCount - 1
            cSubArea.Add "" & rs!Nombre, CStr(I)
            rs.MoveNext
        Next I
    End If
End Sub

Public Sub Carga(ByRef rs As ADODB.Recordset)

    CargaUsuario
    Dim I As Integer
    If rs.RecordCount <> 0 Then
        rs.MoveFirst
        For I = 0 To rs.RecordCount
            rs!Usuario = cUsuario(rs!IDPersonal)
            rs.Update
            rs.MoveNext
        Next I
    End If
    
    
End Sub

Public Function email() As ADODB.Recordset
    On Error GoTo ControlErrores
    
    Dim objConexion As clsConexionUsuario
    Set objConexion = New clsConexionUsuario
    
    strSQL = "Select codigo as codigo, " & _
    "email1 From Personal "
    
    Set email = objConexion.Consulta(strSQL)
    
    Set objConexion = Nothing
    Exit Function
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "email"
End Function
