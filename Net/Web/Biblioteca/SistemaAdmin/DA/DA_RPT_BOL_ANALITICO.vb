Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE
Public Class DA_RPT_BOL_ANALITICO
    Inherits DA_BASE
    Public Function LST(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(11) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_ANALITICO.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO_ANALITICO", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_ANALITICO.TX_TITULO_ANALITICO
            arrParam(2) = New SqlParameter("TX_AUTOR_ANALITICO", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_ANALITICO.TX_AUTOR_ANALITICO
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_ANALITICO.TX_DESCRIPTOR
            arrParam(4) = New SqlParameter("TX_TODOS", SqlDbType.VarChar, 100)
            arrParam(4).Value = BE_ANALITICO.TX_TODOS
            arrParam(5) = New SqlParameter("ID_MATERIAL_INI", SqlDbType.Int)
            arrParam(5).Value = BE_ANALITICO.ID_MATERIAL_INI
            arrParam(6) = New SqlParameter("ID_MATERIAL_FIN", SqlDbType.Int)
            arrParam(6).Value = BE_ANALITICO.ID_MATERIAL_FIN
            arrParam(7) = New SqlParameter("FE_INICIAL", SqlDbType.Char, 8)
            arrParam(7).Value = BE_ANALITICO.FE_INICIAL
            arrParam(8) = New SqlParameter("FE_FINAL", SqlDbType.Char, 8)
            arrParam(8).Value = BE_ANALITICO.FE_FINAL
            arrParam(9) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            arrParam(9).Value = BE_ANALITICO.ID_AUTOR
            arrParam(10) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(10).Value = BE_ANALITICO.ID_DESCRIPTOR
            Return DataHelper.ObtenerDR(CN, "pkg_rpt_bol_analitico.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
