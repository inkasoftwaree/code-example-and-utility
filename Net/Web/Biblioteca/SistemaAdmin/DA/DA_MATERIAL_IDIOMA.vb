Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_MATERIAL_IDIOMA
    Inherits DA_BASE
    Public Function ADD(ByVal TR As SqlTransaction, ByVal BE_MATERIAL_IDIOMA As BE_MATERIAL_IDIOMA) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_IDIOMA", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL_IDIOMA.ID_IDIOMA
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL_IDIOMA.ID_MATERIAL
            arrParam(2) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("matERIAL_idiOMA_ADD", arrParam)
            Else
                DataHelper.EjecutarQRTx(TR, "matERIAL_idiOMA_ADD", arrParam)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function DEL(ByVal TR As SqlTransaction, ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("matERIAL_idiOMA_del", arrParam)
            Else
                DataHelper.EjecutarQRTx(TR, "matERIAL_idiOMA_del", arrParam)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST(ByVal CN As SqlConnection, ByVal BE_MATERIAL_IDIOMA As BE_MATERIAL_IDIOMA) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL_IDIOMA.ID_MATERIAL
            Return DataHelper.ObtenerDR(CN, "[PKG_MATERIAL_IDIOMA_LST]", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
