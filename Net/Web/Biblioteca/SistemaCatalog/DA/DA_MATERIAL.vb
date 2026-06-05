Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_MATERIAL
    Inherits DA_BASE
    Public Function LST(ByVal CN As OracleConnection, ByVal MATERIAL As BE.BE_MATERIAL) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(7) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_TIPO_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = MATERIAL.ID_TIPO_MATERIAL
            arrParam(2) = New OracleParameter("TX_TITULO_MATERIAL", OracleDbType.NVarchar2, 150, ParameterDirection.Input)
            arrParam(2).Value = MATERIAL.TX_TITULO_MATERIAL
            arrParam(3) = New OracleParameter("TX_AUTOR_MATERIAL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(3).Value = MATERIAL.TX_AUTOR_MATERIAL
            arrParam(4) = New OracleParameter("TX_DESCRIPTOR", OracleDbType.NVarchar2, 200, ParameterDirection.Input)
            arrParam(4).Value = MATERIAL.TX_DESCRIPTOR
            arrParam(5) = New OracleParameter("ID_AUTOR", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(5).Value = MATERIAL.ID_AUTOR
            arrParam(6) = New OracleParameter("ID_DESCRIPTOR", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(6).Value = MATERIAL.ID_DESCRIPTOR
            arrParam(7) = New OracleParameter("TX_TODOS", OracleDbType.NVarchar2, 200, ParameterDirection.Input)
            arrParam(7).Value = MATERIAL.TX_TODOS
            Return OracleHelper.ObtenerDR(CN, "PKG_EXT_MATERIAL.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function ID(ByVal cn As OracleConnection, ByVal BE_MATERIAL As BE.BE_MATERIAL) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_MATERIAL.ID_MATERIAL
            Return OracleHelper.ObtenerDR(cn, "PKG_EXT_MATERIAL.ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
