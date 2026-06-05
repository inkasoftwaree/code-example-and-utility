Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_AUTOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_INVENTARIO
    Inherits DA_BASE
    Public Function LST(ByVal cn As SqlConnection, ByVal MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(12) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = MATERIAL.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO", SqlDbType.VarChar, 100)
            arrParam(1).Value = MATERIAL.TX_TITULO_MATERIAL
            arrParam(2) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 100)
            arrParam(2).Value = MATERIAL.TX_AUTOR_MATERIAL
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = MATERIAL.TX_DESCRIPTOR

            arrParam(4) = New SqlParameter("PIE_TX_CIUDAD", SqlDbType.VarChar, 100)
            arrParam(4).Value = MATERIAL.PIE_TX_CIUDAD
            arrParam(5) = New SqlParameter("PIE_TX_EDITORIAL", SqlDbType.VarChar, 100)
            arrParam(5).Value = MATERIAL.PIE_TX_EDITORIAL

            arrParam(6) = New SqlParameter("TX_TODOS_CAMPOS", SqlDbType.VarChar, 100)
            arrParam(6).Value = MATERIAL.TX_TODOS
            arrParam(7) = New SqlParameter("@FE_INGRESO_INICIAL", SqlDbType.Char, 8)
            arrParam(7).Value = MATERIAL.FE_INICIAL
            arrParam(8) = New SqlParameter("@FE_INGRESO_FINAL", SqlDbType.Char, 8)
            arrParam(8).Value = MATERIAL.FE_FINAL
            arrParam(9) = New SqlParameter("ID_MATERIAL_INICIAL", SqlDbType.Int)
            arrParam(9).Value = MATERIAL.ID_MATERIAL_INICIAL
            arrParam(10) = New SqlParameter("ID_MATERIAL_FINAL", SqlDbType.Int)
            arrParam(10).Value = MATERIAL.ID_MATERIAL_FINAL
            arrParam(11) = New SqlParameter("ID_UBICACION", SqlDbType.Int)
            arrParam(11).Value = MATERIAL.ID_UBICACION
            Return DataHelper.ObtenerDR(cn, "PKG_INVENTARIO_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class