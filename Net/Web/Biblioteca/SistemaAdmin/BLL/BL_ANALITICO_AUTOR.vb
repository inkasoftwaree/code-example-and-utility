Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_ANALITICO_AUTOR
    Inherits BL_BASE
    Private data As New DA_ANALITICO_AUTOR
    Public Function ADD(ByVal BE_ANALITICO_AUTOR As BE_ANALITICO_AUTOR) As Integer
        Try
            Return data.ADD(Nothing, BE_ANALITICO_AUTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function DEL(ByVal BE_ANALITICO_AUTOR As BE_ANALITICO_AUTOR) As Integer
        Try
            Return data.DEL(Nothing, BE_ANALITICO_AUTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST(ByVal BE_ANALITICO_AUTOR As BE_ANALITICO_AUTOR) As List(Of BE_ANALITICO_AUTOR)
        Dim _RESULTADO As New List(Of BE_ANALITICO_AUTOR)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST(CN, BE_ANALITICO_AUTOR)
            While dr.Read
                Dim _ITEM As New BE_ANALITICO_AUTOR
                _ITEM.ID_AUTOR = Dame_Entero(dr("ID_AUTOR"))
                _ITEM.ID_ANALITICO = Dame_Entero(dr("ID_ANALITICO"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(dr("TX_AUTOR"))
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
        data = New DA_ANALITICO_AUTOR
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class