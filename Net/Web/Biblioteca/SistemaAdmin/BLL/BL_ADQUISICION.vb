Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_ADQUISICION
    Inherits BL_BASE
    Private data As DA_ADQUISICION
    Public Function ADD(ByVal BE_ADQUISICION As BE_ADQUISICION) As Integer
        Try
            Return data.ADD(Nothing, BE_ADQUISICION)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function EDIT(ByVal BE_ADQUISICION As BE_ADQUISICION) As Integer
        Try
            Return data.EDIT(Nothing, BE_ADQUISICION)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function DEL(ByVal BE_ADQUISICION As BE_ADQUISICION) As Integer
        Try
            Return data.DEL(Nothing, BE_ADQUISICION)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST(ByVal BE_ADQUISICION As BE_ADQUISICION) As List(Of BE_ADQUISICION)
        Dim cn As New SqlConnection(data.TX_ESQUEMA)
        Dim dr As SqlDataReader = Nothing
        Dim _RESULTADO As New List(Of BE_ADQUISICION)
        Try
            dr = data.LST(cn, BE_ADQUISICION)
            While dr.Read
                Dim _ITEM As New BE_ADQUISICION
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUISICION"))
                _ITEM.FE_ADQUISICION = Dame_Texto(dr("FE_ADQUISICION"))
                _ITEM.NU_ADQUISICION = Dame_Entero(dr("NU_ADQUISICION"))
                _ITEM.TX_OBSERVACION = Dame_Texto(dr("TX_OBSERVACION"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_FORMA_INGRESO = Dame_Entero(dr("ID_FORMA_INGRESO"))
                _ITEM.TX_VOLUMEN = Dame_Texto(dr("TX_VOLUMEN"))
                _ITEM.TX_PERIODO = Dame_Texto(dr("TX_PERIODO"))
                _ITEM.TX_ANO = Dame_Texto(dr("TX_ANO"))
                _ITEM.TX_FORMA_INGRESO = Dame_Texto(dr("TX_FORMA_INGRESO"))
                _ITEM.TX_UBICACION = Dame_Texto(dr("TX_UBICACION"))
                _ITEM.ID_UBICACION = Dame_Entero(dr("ID_UBICACION"))
                _ITEM.QT_ANALITICO = Dame_Entero(dr("QT_ANALITICO"))
                _ITEM.ID_TIPO_PRESTAMO = Dame_Entero(dr("ID_TIPO_PRESTAMO"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Function ID(ByVal BE_ADQUISICION As BE_ADQUISICION) As BE_ADQUISICION
        Dim cn As New SqlConnection(data.TX_ESQUEMA)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(cn, BE_ADQUISICION)
            Dim _ITEM As New BE_ADQUISICION
            If dr.Read Then
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUISICION"))
                _ITEM.FE_ADQUISICION = Dame_Texto(dr("FE_ADQUISICION"))
                _ITEM.NU_ADQUISICION = Dame_Entero(dr("NU_ADQUISICION"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.TX_VOLUMEN = Dame_Texto(dr("TX_VOLUMEN"))
                _ITEM.TX_PERIODO = Dame_Texto(dr("TX_PERIODO"))
                _ITEM.TX_ANO = Dame_Texto(dr("TX_ANO"))
                _ITEM.ID_FORMA_INGRESO = Dame_Entero(dr("ID_FORMA_INGRESO"))
                _ITEM.ID_UBICACION = Dame_Entero(dr("ID_UBICACION"))
                _ITEM.TX_OBSERVACION = Dame_Texto(dr("TX_OBSERVACION"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

  


    Public Function NU_ADQUISICION() As Integer
        Dim cn As New SqlConnection(data.TX_ESQUEMA)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.NU_ADQUISICION(cn)
            If dr.Read Then
                Return Dame_Entero(dr("NU_ADQUISICION"))
            End If
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    Public Sub New()
        data = New DA_ADQUISICION
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class