Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_TIPO
    Inherits DA_BASE

    Public Function LST(ByVal cn As OracleConnection, ByVal BE_TIPO As BE.BE_TIPO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_GRUPO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_TIPO.ID_GRUPO
            arrParam(2) = New OracleParameter("TX_TIPO", OracleDbType.Varchar2, 100, ParameterDirection.Input)
            arrParam(2).Value = BE_TIPO.TX_TIPO
            Return OracleHelper.ObtenerDR(cn, "PKG_TIPOS.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function lst_x_codigo(ByVal cn As OracleConnection, ByVal BE_TIPO As BE.BE_TIPO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_TIPO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_TIPO.ID_TIPO
            Return OracleHelper.ObtenerDR(cn, "pkg_tipos.LST_X_CODIGO", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST_ACTIVOS(ByVal cn As OracleConnection, ByVal BE_TIPO As BE.BE_TIPO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_GRUPO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_TIPO.ID_GRUPO
            Return OracleHelper.ObtenerDR(cn, "PKG_TIPOS.LST_ACTIVOS", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


End Class
