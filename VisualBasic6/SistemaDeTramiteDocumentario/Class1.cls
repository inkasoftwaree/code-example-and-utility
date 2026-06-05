VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUbigeo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private strSql As String
Private Const strModulo As String = "Ubigeo"

Public Enum ETabla_
    Provincia
    Distrito
End Enum

Private objFunciones As ClsFunciones



Public Sub Ubigeo(TipoTabla As ETabla_, strTexto As String, dgr As DataGrid)
    If Trim$(strTexto) = "" Then
        MsgBox ("Por favor ingrese algun Criterio")
        Exit Sub
    End If
    On Error GoTo ControlErrores
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    If TipoTabla = Distrito Then
        
        strSql = "SELECT TOP 30 Ubigeo.region AS Región, Ubigeo.provincia AS Provincia, " & _
        "Ubigeo.distrito AS Distrito, Ubigeo.ubiregion As ubiregion, Ubigeo.ubiprovincia As ubiprovincia, Ubigeo.ubidistrito As ubidistrito " & _
        "From Ubigeo WHERE Ubigeo.distrito LIKE '%?%' ORDER BY Ubigeo.distrito "
        Set Rs = objConexion.Consulta(objFunciones.Parametros(strSql, strTexto))
        
        Set dgr.DataSource = Rs
        
        dgr.Columns(0).Width = 2000
        dgr.Columns(0).Caption = "Región"
        
        dgr.Columns(1).Width = 3100
        dgr.Columns(1).Caption = "Provincia"
        
        dgr.Columns(2).Width = 3200
        dgr.Columns(2).Caption = "Distrito"
        dgr.Columns(2).Button = True
        
        
        dgr.Columns(3).Width = 0
        dgr.Columns(4).Width = 0
        dgr.Columns(5).Width = 0
        
    ElseIf TipoTabla = Provincia Then
        
        strSql = "SELECT TOP 30 Ubigeo.region AS Región, Ubigeo.provincia AS Provincia, ' ' As Distrito, Ubigeo.ubiregion As ubiregion, Ubigeo.ubiprovincia As ubiprovincia, 0 As ubidistrito " & _
        "From Ubigeo Where Ubigeo.provincia LIKE '%?%' ORDER BY Ubigeo.Provincia "
        Set Rs = objConexion.Consulta(objFunciones.Parametros(strSql, strTexto))
        
        Set dgr.DataSource = Rs
        
        dgr.Columns(0).Width = 2000
        dgr.Columns(0).Caption = "Región"
        
        dgr.Columns(1).Width = 3100
        dgr.Columns(1).Caption = "Provincia"
        dgr.Columns(1).Button = True
        
        dgr.Columns(2).Width = 0
        
        dgr.Columns(3).Width = 0
        dgr.Columns(4).Width = 0
        dgr.Columns(5).Width = 0
        
    End If
    Set objConexion = Nothing
    Exit Sub
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "Ubigeo"
End Sub

Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub
