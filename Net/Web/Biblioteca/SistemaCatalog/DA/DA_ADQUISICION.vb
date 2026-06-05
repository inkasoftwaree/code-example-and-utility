Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_ADQUISICION
    Inherits DA_BASE
    Public Function LST(ByVal cn As OracleConnection, ByVal BE_ADQUISICION As BE.BE_ADQUISICION) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_ADQUISICION.ID_MATERIAL
            arrParam(2) = New OracleParameter("ID_UBICACION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_ADQUISICION.ID_UBICACION
            Return OracleHelper.ObtenerDR(cn, "PKG_EXT_ADQUISICION.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST_DISPONIBLES(ByVal cn As OracleConnection, ByVal BE_ADQUISICION As BE.BE_ADQUISICION) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_ADQUISICION.ID_MATERIAL
            Return OracleHelper.ObtenerDR(cn, "PKG_EXT_ADQUISICION.LST_DISPONIBLES", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
