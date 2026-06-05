Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE
Public Class DA_RPT_BOL_MATERIAL
    Inherits DA_BASE
    Public Function LST_MATERIAL_MONOGRAFICO(ByVal CN As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(12) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO_MATERIAL", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(2) = New SqlParameter("TX_AUTOR_MATERIAL", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_MATERIAL.TX_AUTOR_MATERIAL
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_MATERIAL.TX_DESCRIPTOR
            arrParam(4) = New SqlParameter("PIE_TX_CIUDAD", SqlDbType.VarChar, 100)
            arrParam(4).Value = BE_MATERIAL.PIE_TX_CIUDAD
            arrParam(5) = New SqlParameter("PIE_TX_EDITORIAL", SqlDbType.VarChar, 100)
            arrParam(5).Value = BE_MATERIAL.TX_EDITORIAL
            arrParam(6) = New SqlParameter("TX_SIGNATURA", SqlDbType.VarChar, 100)
            arrParam(6).Value = BE_MATERIAL.TX_SIGNATURA_MATERIAL
            arrParam(7) = New SqlParameter("TX_TODOS", SqlDbType.VarChar, 100)
            arrParam(7).Value = BE_MATERIAL.TX_TODOS
            arrParam(8) = New SqlParameter("ID_MATERIAL_INI", SqlDbType.Int)
            arrParam(8).Value = BE_MATERIAL.ID_MATERIAL_INI
            arrParam(9) = New SqlParameter("ID_MATERIAL_FIN", SqlDbType.Int)
            arrParam(9).Value = BE_MATERIAL.ID_MATERIAL_FIN
            arrParam(10) = New SqlParameter("FE_INICIAL", SqlDbType.Char, 8)
            arrParam(10).Value = BE_MATERIAL.FE_INICIAL
            arrParam(11) = New SqlParameter("FE_FINAL", SqlDbType.Char, 8)
            arrParam(11).Value = BE_MATERIAL.FE_FINAL
            Return DataHelper.ObtenerDR(CN, "pkg_rpt_bol_material.LST_MATERIAL_MONOGRAFICO", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST_ARTICULO_PERIODISTICO(ByVal CN As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(11) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO_MATERIAL", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(2) = New SqlParameter("TX_AUTOR_MATERIAL", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_MATERIAL.TX_AUTOR_MATERIAL
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_MATERIAL.TX_DESCRIPTOR
            arrParam(4) = New SqlParameter("PIE_TX_CIUDAD", SqlDbType.VarChar, 100)
            arrParam(4).Value = BE_MATERIAL.PIE_TX_CIUDAD
            arrParam(5) = New SqlParameter("PIE_TX_EDITORIAL", SqlDbType.VarChar, 100)
            arrParam(5).Value = BE_MATERIAL.TX_EDITORIAL
            arrParam(6) = New SqlParameter("TX_TODOS", SqlDbType.VarChar, 100)
            arrParam(6).Value = BE_MATERIAL.TX_TODOS
            arrParam(7) = New SqlParameter("ID_MATERIAL_INI", SqlDbType.Int)
            arrParam(7).Value = BE_MATERIAL.ID_MATERIAL_INI
            arrParam(8) = New SqlParameter("ID_MATERIAL_FIN", SqlDbType.Int)
            arrParam(8).Value = BE_MATERIAL.ID_MATERIAL_FIN
            arrParam(9) = New SqlParameter("FE_INICIAL", SqlDbType.Char, 8)
            arrParam(9).Value = BE_MATERIAL.FE_INICIAL
            arrParam(10) = New SqlParameter("FE_FINAL", SqlDbType.Char, 8)
            arrParam(10).Value = BE_MATERIAL.FE_FINAL
            Return DataHelper.ObtenerDR(CN, "pkg_rpt_bol_material.LST_ARTICULO_PERIODISTICO", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
