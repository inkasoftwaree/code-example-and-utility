Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY
Public Class DA_GRUPO_USUARIO
    Inherits DA_BASE
    Public Function ADD(ByVal USUARIO_GRUPO As BE_USUARIO_GRUPO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_USUARIO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = USUARIO_GRUPO.TX_NAT_GUID_USUARIO
            arrParam(1) = New OracleParameter("TX_NAT_GUID_GRUPO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(1).Value = USUARIO_GRUPO.TX_NAT_GUID_GRUPO
            arrParam(2) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(2).Value = USUARIO_GRUPO.TX_USU_CRE
            OracleHelper.EjecutarQR("USUARIO_GRUPO_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
  
    Public Sub ALL_DEL(ByVal USUARIO_GRUPO As BE_USUARIO_GRUPO)
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("TX_USU_CRE", OracleDbType.NVarchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = USUARIO_GRUPO.TX_USU_CRE
            OracleHelper.EjecutarQR("USUARIO_GRUPO_ALL_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
End Class
