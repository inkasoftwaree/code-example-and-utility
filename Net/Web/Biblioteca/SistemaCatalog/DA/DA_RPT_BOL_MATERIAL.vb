Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_RPT_BOL_MATERIAL
    Inherits DA_BASE
    Public Function lst(ByVal MATERIAL As BE.BE_MATERIAL) As DataTable
        Dim arrParam() As OracleParameter = New OracleParameter(12) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            arrParam(1) = New OracleParameter("ID_TIPO_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = MATERIAL.ID_TIPO_MATERIAL
            arrParam(2) = New OracleParameter("TX_TITULO_MATERIAL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(2).Value = MATERIAL.TX_TITULO_MATERIAL
            arrParam(3) = New OracleParameter("TX_AUTOR_MATERIAL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(3).Value = MATERIAL.TX_AUTOR_MATERIAL
            arrParam(4) = New OracleParameter("TX_DESCRIPTOR", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(4).Value = MATERIAL.TX_DESCRIPTOR
            arrParam(5) = New OracleParameter("PIE_TX_CIUDAD", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(5).Value = MATERIAL.PIE_TX_CIUDAD
            arrParam(6) = New OracleParameter("PIE_TX_EDITORIAL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(6).Value = MATERIAL.PIE_TX_EDITORIAL
            arrParam(7) = New OracleParameter("TX_SIGNATURA", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(7).Value = MATERIAL.TX_SIGNATURA
            arrParam(8) = New OracleParameter("TX_TODOS", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(8).Value = MATERIAL.TX_TODOS
            arrParam(9) = New OracleParameter("ID_MATERIAL_INI", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(9).Value = MATERIAL.ID_MATERIAL_INI
            arrParam(10) = New OracleParameter("ID_MATERIAL_FIN", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(10).Value = MATERIAL.ID_MATERIAL_FIN
            arrParam(11) = New OracleParameter("FE_INICIAL", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(11).Value = MATERIAL.FE_INICIAL
            arrParam(12) = New OracleParameter("FE_FINAL", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(12).Value = MATERIAL.FE_FINAL
            Return OracleHelper.ObtenerDT("pkg_rpt_bol_material.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
