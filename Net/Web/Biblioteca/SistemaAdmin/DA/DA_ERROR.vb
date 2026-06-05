Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_ERROR
    Inherits DA_BASE

    Public Sub Agregar(ByVal BE_ERROR As BE_ERROR)
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("TX_TIPO_ERROR", SqlDbType.VarChar, 200)
            arrParam(0).Value = BE_ERROR.TX_TIPO_ERROR
            arrParam(1) = New SqlParameter("TX_DESCRIPCION_ERROR", SqlDbType.VarChar, 500)
            arrParam(1).Value = BE_ERROR.TX_DESCRIPCION_ERROR
            arrParam(2) = New SqlParameter("TX_USUARIO", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            arrParam(3) = New SqlParameter("TX_UBICACION", SqlDbType.VarChar, 200)
            arrParam(3).Value = BE_ERROR.TX_UBICACION
            DataHelper.EjecutarQR("ERROR_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

End Class
