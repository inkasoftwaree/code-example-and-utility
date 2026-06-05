Option Strict On
Option Explicit On
Imports System.Configuration
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Runtime.InteropServices
Imports JNE.UTILITARIO.Funciones
Public Interface IEntity
    Function ObtenerDR(ByVal cn As OracleConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As OracleDataReader
    Function ObtenerDT(ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As DataTable
    ' Function ObtenerDS(ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As DataSet
    Function EjecutarQR(ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As Integer
    'Function EjecutarES(ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As Object
End Interface
Public Class Oracle_Entity
    '   Inherits ServicedComponent
    Implements IEntity
    Implements IDisposable
    Private TX_CONEXION As String = ""
    '  <AutoComplete()> _
    Public Function ObtenerDR(ByVal cn As OracleConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As OracleDataReader Implements IEntity.ObtenerDR
        Try
            Dim result As OracleDataReader = Oracle_Helper.ExecuteReader(cn, CommandType.StoredProcedure, nombreSP, parametros)
            Return result
        Catch ex As OracleException
            ex.Data.Add("TIPO_ERROR", "EN BASE DE DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GetSentenciaSQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "EN CODIGO CAPA DE DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        End Try
    End Function

    ' <AutoComplete()> _
    Public Function ObtenerDT(ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As DataTable Implements IEntity.ObtenerDT
        Dim cn As New OracleConnection(TX_CONEXION)
        Try
            Dim result As DataTable = Oracle_Helper.ExecuteDataTable(cn, CommandType.StoredProcedure, nombreSP, parametros)
            Return result
        Catch ex As OracleException
            ex.Data.Add("BD_ERROR", ex.Number)
            ex.Data.Add("BD_CONSULTA_ORIGEN", GetSentenciaSQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("DA_ERROR", e.Message)
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function

    Public Function EjecutarQR(ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As Integer Implements IEntity.EjecutarQR
        Dim cn As New OracleConnection(TX_CONEXION)
        Try
            Dim result As Integer = Oracle_Helper.ExecuteNonQuery(cn, CommandType.StoredProcedure, nombreSP, parametros)
            Return result
        Catch ex As OracleException
            ex.Data.Add("BD_ERROR", ex.Number)
            ex.Data.Add("BD_CONSULTA_ORIGEN", GetSentenciaSQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("DA_ERROR", e.Message)
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function

    Public Function EjecutarQRTx(ByVal objConection As OracleConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As Integer 'Implements IEntity.EjecutarQR
        Dim cn As New OracleConnection(TX_CONEXION)
        Try
            Dim result As Integer = Oracle_Helper.ExecuteNonQuery(objConection, CommandType.StoredProcedure, nombreSP, parametros)
            Return result
        Catch ex As OracleException
            ex.Data.Add("BD_ERROR", ex.Number)
            ex.Data.Add("BD_CONSULTA_ORIGEN", GetSentenciaSQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("DA_ERROR", e.Message)
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function


    Public Sub New(ByVal TX_ESQUEMA As String, ByVal KEY As String)
        TX_CONEXION = Encriptar_Desencriptar.Desencriptar_CN(TX_ESQUEMA, KEY)
    End Sub

    Public Sub RESET_CONEXION(ByVal TX_ESQUEMA As String, ByVal KEY As String)
        TX_CONEXION = Encriptar_Desencriptar.Desencriptar_CN(TX_ESQUEMA, KEY)
    End Sub



    Private disposedValue As Boolean = False

    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then

                ' TODO: Liberar otro estado (objetos administrados).
            End If
            TX_CONEXION = Nothing
            ' TODO: Liberar su propio estado (objetos no administrados).
            ' TODO: Establecer campos grandes como Null.
        End If
        Me.disposedValue = True
    End Sub

#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

End Class ' END CLASS DEFINITION Entity

