Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_ANALITICO_AUTOR
    Inherits DA_BASE

    Public Function ADD(ByVal TR As SqlTransaction, ByVal BE_ANALITICO_AUTOR As BE_ANALITICO_AUTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(2) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO_AUTOR.ID_AUTOR
            ARRPARAM(1) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(1).Value = BE_ANALITICO_AUTOR.ID_ANALITICO
            ARRPARAM(2) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            ARRPARAM(2).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("ANALITICO_AUTOR_ADD", ARRPARAM)
            Else
                DataHelper.EjecutarQRTx(TR, "ANALITICO_AUTOR_ADD", ARRPARAM)
            End If
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function DEL(ByVal TR As SqlTransaction, ByVal BE_ANALITICO_AUTOR As BE_ANALITICO_AUTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO_AUTOR.ID_ANALITICO
            ARRPARAM(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(1).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("ANALITICO_AUTOR_DEL", ARRPARAM)
            Else
                DataHelper.EjecutarQRTx(TR, "ANALITICO_AUTOR_DEL", ARRPARAM)
            End If
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function LST(ByVal CN As SqlConnection, ByVal BE_ANALITICO_AUTOR As BE_ANALITICO_AUTOR) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO_AUTOR.ID_ANALITICO
            Return DataHelper.ObtenerDR(CN, "PKG_ANALITICO_AUTOR_LST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

End Class

