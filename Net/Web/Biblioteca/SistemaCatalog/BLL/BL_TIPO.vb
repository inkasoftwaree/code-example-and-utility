Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones

Public Class BL_TIPO
    Inherits BL_BASE
    Private data As New DA.DA_TIPO
 


    Public Function lst(ByVal BE_TIPO As BE.BE_TIPO) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As New List(Of BE.BE_TIPO)
        Dim CN As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.lst(CN, BE_TIPO)
            While dr.Read
                Dim _ITEM As New BE.BE_TIPO
                _ITEM.ID_TIPO = Dame_Entero(dr("ID_TIPO"))
                _ITEM.TX_TIPO = Dame_Texto(dr("TX_DESCRI"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Function lst_x_codigo(ByVal BE_TIPO As BE.BE_TIPO) As BE.BE_TIPO
        Dim _ITEM As New BE.BE_TIPO
        Dim CN As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.lst_x_codigo(CN, BE_TIPO)
            If dr.Read Then
                _ITEM.ID_TIPO = Dame_Entero(dr("ID_TIPO"))
                _ITEM.TX_TIPO = Dame_Texto(dr("TX_DESCRI"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.ID_GRUPO = Dame_Entero(dr("id_grupo"))
                _ITEM.TX_GRUPO = Dame_Texto(dr("TX_GRUPO"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
              pCerrarDR(CN, dr)
        End Try
    End Function

    Public Function LST_ACTIVOS(ByVal BE_TIPO As BE.BE_TIPO) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As New List(Of BE.BE_TIPO)
        Dim CN As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.LST_ACTIVOS(CN, BE_TIPO)
            While dr.Read
                Dim _ITEM As New BE.BE_TIPO
                _ITEM.ID_TIPO = Dame_Entero(dr("ID_TIPO"))
                _ITEM.TX_TIPO = Dame_Texto(dr("TX_DESCRI"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
               pCerrarDR(CN, dr)
        End Try
    End Function
    Public Sub New()
        data = New DA.DA_TIPO
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class