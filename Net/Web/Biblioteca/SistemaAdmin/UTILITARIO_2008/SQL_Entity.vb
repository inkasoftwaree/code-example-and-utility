Option Strict On
Option Explicit On
Imports System.Configuration
Imports System.Data.Sql
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Runtime.InteropServices
Imports UTILITARIO.Funciones
Imports System.Diagnostics
Imports System.Reflection

Public Interface I_Entity_SQL_Server
    'Function ObtenerDR(ByVal cn As OracleConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As OracleParameter) As OracleDataReader
    Function ObtenerDR(ByVal tr As SqlTransaction, ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As SqlDataReader
    Function ObtenerDR(ByVal cn As SqlConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As SqlDataReader
    Function ObtenerDT(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As DataTable
    Function ObtenerDS(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As DataSet
    Function EjecutarQR(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As Integer
    Function EjecutarES(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As Object
End Interface

'<Transaction(TransactionOption.Supported), JustInTimeActivation(True), Synchronization(System.EnterpriseServices.SynchronizationOption.Required)> _
Public Class SQL_Entity
    '   Inherits ServicedComponent
    Implements I_Entity_SQL_Server
    Implements IDisposable
    Private TX_CADENA_CONEXION_ As String = ""
    Private TX_ESQUEMA_ As String = ""
    Private NOMBRE_PROCEDIMIENTO_ As String = ""

    Public Property TX_ESQUEMA() As String
        Get
            Return TX_ESQUEMA_
        End Get
        Set(ByVal value As String)
            TX_ESQUEMA_ = value
        End Set
    End Property

    Public ReadOnly Property NOMBRE_PROCEDIMIENTO() As String
        Get
            Return NOMBRE_PROCEDIMIENTO_
        End Get
    End Property

    Public Function ObtenerDR(ByVal tr As SqlTransaction, ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As SqlDataReader Implements I_Entity_SQL_Server.ObtenerDR
        Try
            NOMBRE_PROCEDIMIENTO_ = nombreSP
            Dim result As SqlDataReader = SQL_Helper.ExecuteReader(tr, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
            Return result
        Catch ex As SqlException
            ex.Data.Add("TIPO_ERROR", "BASE_DE_DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GET_SENTENCIA_SQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "CAPA_DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        End Try
    End Function
    Public Function ObtenerDR(ByVal cn As SqlConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As SqlDataReader Implements I_Entity_SQL_Server.ObtenerDR
        Try
            NOMBRE_PROCEDIMIENTO_ = nombreSP
            Dim result As SqlDataReader = SQL_Helper.ExecuteReader(cn, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
            Return result
        Catch ex As SqlException
            ex.Data.Add("TIPO_ERROR", "BASE_DE_DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GET_SENTENCIA_SQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "CAPA_DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        End Try
    End Function
 
    ' <AutoComplete()> _
    Public Function ObtenerDT(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As DataTable Implements I_Entity_SQL_Server.ObtenerDT
        NOMBRE_PROCEDIMIENTO_ = nombreSP
        Dim cn As New SqlConnection(TX_CADENA_CONEXION_)
        Try
            Dim result As DataTable = SQL_Helper.ExecuteDataTable(cn, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
            Return result
        Catch ex As SqlException
            ex.Data.Add("TIPO_ERROR", "BASE_DE_DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GET_SENTENCIA_SQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "CAPA_DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function

    '<AutoComplete()> _
    Public Function ObtenerDS(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As DataSet Implements I_Entity_SQL_Server.ObtenerDS
        NOMBRE_PROCEDIMIENTO_ = nombreSP
        Dim cn As New SqlConnection(TX_CADENA_CONEXION_)
        Try
            Dim result As DataSet = SQL_Helper.ExecuteDataset(cn, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
            Return result
        Catch ex As SqlException
            ex.Data.Add("TIPO_ERROR", "BASE_DE_DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GET_SENTENCIA_SQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "CAPA_DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function

    '    <AutoComplete()> _
    Public Function EjecutarQR(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As Integer Implements I_Entity_SQL_Server.EjecutarQR
        NOMBRE_PROCEDIMIENTO_ = nombreSP
        Dim cn As New SqlConnection(TX_CADENA_CONEXION_)
        Try
            Dim result As Integer = SQL_Helper.ExecuteNonQuery(cn, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
            Return result
        Catch ex As SqlException
            ex.Data.Add("TIPO_ERROR", "BASE_DE_DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GET_SENTENCIA_SQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "CAPA_DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function
    Public Function EjecutarQRTx(ByVal objTransaction As SqlTransaction, ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As Integer 'Implements IEntity.EjecutarQR
        NOMBRE_PROCEDIMIENTO_ = nombreSP
        Dim result As Integer = SQL_Helper.ExecuteNonQuery(objTransaction, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
        Return result
    End Function

    Public Function EjecutarQRTx(ByVal objConection As SqlConnection, ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As Integer 'Implements IEntity.EjecutarQR
        NOMBRE_PROCEDIMIENTO_ = nombreSP
        Dim result As Integer = SQL_Helper.ExecuteNonQuery(objConection, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
        Return result
    End Function

    '   <AutoComplete()> _
    Public Function EjecutarESstr(ByVal nombreSP As String, ByVal ParamArray parametros() As SqlParameter) As Object Implements I_Entity_SQL_Server.EjecutarES
        NOMBRE_PROCEDIMIENTO_ = nombreSP
        Dim cn As New SqlConnection(TX_CADENA_CONEXION_)
        Try
            Dim result As Object = SQL_Helper.ExecuteScalar(cn, CommandType.StoredProcedure, TX_ESQUEMA_ & "." & nombreSP, parametros)
            Return result
        Catch ex As SqlException
            ex.Data.Add("TIPO_ERROR", "BASE_DE_DATOS")
            ex.Data.Add("BD_CONSULTA_ORIGEN", GET_SENTENCIA_SQL(nombreSP, parametros))
            Throw ex
        Catch e As Exception
            e.Data.Add("TIPO_ERROR", "CAPA_DATOS")
            e.Data.Add("BD_CONSULTA_ORIGEN", nombreSP)
            Throw e
        Finally
            cn.Close()
            cn.Dispose()
            cn = Nothing
        End Try
    End Function


    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes

    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If
            TX_CADENA_CONEXION_ = Nothing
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

    Public Sub New(ByVal TX_CONEXION_ As String, ByVal KEY As String)
        TX_CADENA_CONEXION_ = Encriptar_Desencriptar.Desencriptar_CN(TX_CONEXION_, KEY)
    End Sub

End Class

