Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
Public Class BL_ADQUISICION
    Inherits BL_BASE
    Private data As DA.DA_ADQUISICION
    Public Function LST(ByVal BE_ADQUISICION As BE.BE_ADQUISICION) As List(Of BE.BE_ADQUISICION)
        Dim cn As New OracleConnection(data.TX_ESQUEMA)
        Dim dr As OracleDataReader = Nothing
        Dim _RESULTADO As New List(Of BE.BE_ADQUISICION)
        Try
            dr = data.LST(cn, BE_ADQUISICION)
            While dr.Read
                Dim _ITEM As New BE.BE_ADQUISICION
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUISICION"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function


    Public Function LST_DISPONIBLES(ByVal BE_ADQUISICION As BE.BE_ADQUISICION) As List(Of BE.BE_ADQUISICION)
        Dim cn As New OracleConnection(data.TX_ESQUEMA)
        Dim dr As OracleDataReader = Nothing
        Dim _RESULTADO As New List(Of BE.BE_ADQUISICION)
        Try
            dr = data.LST_DISPONIBLES(cn, BE_ADQUISICION)
            While dr.Read
                Dim _ITEM As New BE.BE_ADQUISICION
                _ITEM.QT_ADQUISICIONES = Dame_Entero(dr("QT_ADQUISICIONES"))
                _ITEM.TX_UBICACION = Dame_Texto(dr("TX_UBICACION"))
                _ITEM.ID_UBICACION = Dame_Entero(dr("ID_UBICACION"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    Public Sub New()
        data = New DA.DA_ADQUISICION
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class