Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_ANALITICO
    Inherits DA_BASE
    Public Function LST(ByVal CN As OracleConnection, ByVal ANALITICO As BE.BE_ANALITICO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(8) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_TIPO_MATERIAL", OracleDbType.NVarchar2, 150, ParameterDirection.Input)
            arrParam(1).Value = ANALITICO.ID_TIPO_MATERIAL
            arrParam(2) = New OracleParameter("ID_MATERIAL", OracleDbType.NVarchar2, 150, ParameterDirection.Input)
            arrParam(2).Value = ANALITICO.ID_MATERIAL
            arrParam(3) = New OracleParameter("TX_TITULO_ANALITICO", OracleDbType.NVarchar2, 200, ParameterDirection.Input)
            arrParam(3).Value = ANALITICO.TX_TITULO_ANALITICO
            arrParam(4) = New OracleParameter("tx_autor_", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(4).Value = ANALITICO.TX_AUTOR_ANALITICO
            arrParam(5) = New OracleParameter("TX_DESCRIPTOR", OracleDbType.NVarchar2, 250, ParameterDirection.Input)
            arrParam(5).Value = ANALITICO.TX_DESCRIPTOR
            arrParam(6) = New OracleParameter("ID_AUTOR", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(6).Value = ANALITICO.ID_AUTOR
            arrParam(7) = New OracleParameter("ID_DESCRIPTOR", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(7).Value = ANALITICO.ID_DESCRIPTOR
            arrParam(8) = New OracleParameter("tx_todos", OracleDbType.NVarchar2, 200, ParameterDirection.Input)
            arrParam(8).Value = ANALITICO.TX_TODOS
            Return OracleHelper.ObtenerDR(CN, "PKG_EXT_ANALITICO.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function ID(ByVal cn As OracleConnection, ByVal BE_ANALITICO As BE.BE_ANALITICO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_ANALITICO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_ANALITICO.ID_ANALITICO
            Return OracleHelper.ObtenerDR(cn, "PKG_EXT_ANALITICO.ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
