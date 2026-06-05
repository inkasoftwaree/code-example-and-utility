Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_RPT_BOL_ANALITICO
    Inherits DA_BASE
    Public Function lst(ByVal ANALITICO As BE.BE_ANALITICO) As DataTable
        Dim arrParam() As OracleParameter = New OracleParameter(11) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_TIPO_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = ANALITICO.ID_TIPO_MATERIAL
            arrParam(2) = New OracleParameter("TX_TITULO_ANALITICO", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(2).Value = ANALITICO.TX_TITULO_ANALITICO
            arrParam(3) = New OracleParameter("TX_AUTOR_ANALITICO", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(3).Value = ANALITICO.TX_AUTOR_ANALITICO
            arrParam(4) = New OracleParameter("TX_DESCRIPTOR", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(4).Value = ANALITICO.TX_DESCRIPTOR
            arrParam(5) = New OracleParameter("TX_TODOS", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(5).Value = ANALITICO.TX_TODOS
            arrParam(6) = New OracleParameter("ID_MATERIAL_INI", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(6).Value = ANALITICO.ID_MATERIAL_INI
            arrParam(7) = New OracleParameter("ID_MATERIAL_FIN", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(7).Value = ANALITICO.ID_MATERIAL_FIN
            arrParam(8) = New OracleParameter("FE_INICIAL", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(8).Value = ANALITICO.FE_INICIAL
            arrParam(9) = New OracleParameter("FE_FINAL", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(9).Value = ANALITICO.FE_FINAL
            arrParam(10) = New OracleParameter("ID_AUTOR", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(10).Value = ANALITICO.ID_AUTOR
            arrParam(11) = New OracleParameter("ID_DESCRIPTOR", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(11).Value = ANALITICO.ID_DESCRIPTOR
            Return OracleHelper.ObtenerDT("pkg_rpt_bol_analitico.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
