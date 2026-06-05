Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_ERROR
    Inherits DA_BASE

    Public Sub Agregar(ByVal BE_ERROR As BE.BE_ERROR)
        Dim arrParam() As OracleParameter = New OracleParameter(3) {}
        Try
            arrParam(0) = New OracleParameter("TX_TIPO_ERROR", OracleDbType.Varchar2, 20, ParameterDirection.InputOutput)
            arrParam(0).Value = BE_ERROR.TX_TIPO_ERROR
            arrParam(1) = New OracleParameter("TX_DESCRIPCION_ERROR", OracleDbType.Varchar2, 500, ParameterDirection.Input)
            arrParam(1).Value = BE_ERROR.TX_DESCRIPCION_ERROR
            arrParam(2) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(2).Value = BE_ERROR.TX_USU_CRE
            arrParam(3) = New OracleParameter("TX_UBICACION", OracleDbType.Varchar2, 200, ParameterDirection.Input)
            arrParam(3).Value = BE_ERROR.TX_UBICACION
            OracleHelper.EjecutarQR("ERROR_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

End Class
