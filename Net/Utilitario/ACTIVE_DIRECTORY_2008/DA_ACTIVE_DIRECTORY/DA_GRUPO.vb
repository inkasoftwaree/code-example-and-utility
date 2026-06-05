Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones
Public Class DA_GRUPO
    Inherits DA_BASE
    Public Function ADD(ByVal GRUPO As BE_GRUPO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(6) {}
        Try
            arrParam(0) = New OracleParameter("TX_NOMBRE", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
            arrParam(0).Value = GRUPO.TX_NOMBRE
            arrParam(1) = New OracleParameter("TX_NOMBRE_VISTA", OracleDbType.NVarchar2, 150, ParameterDirection.Input)
            arrParam(1).Value = GRUPO.TX_NOMBRE_VISTA
            arrParam(2) = New OracleParameter("TX_RUTA_DOMINIO", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(2).Value = GRUPO.TX_RUTA_DOMINIO
            arrParam(3) = New OracleParameter("TX_DESCRIPCION", OracleDbType.NVarchar2, 400, ParameterDirection.Input)
            arrParam(3).Value = GRUPO.TX_DESCRIPCION
            arrParam(4) = New OracleParameter("TX_NAT_GUID_GRUPO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(4).Value = GRUPO.TX_NAT_GUID_GRUPO
            arrParam(5) = New OracleParameter("ID_GRUPO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(5).Value = GRUPO.ID_GRUPO
            arrParam(6) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(6).Value = GRUPO.TX_USU_CRE
            OracleHelper.EjecutarQR("GRUPO_ADD", arrParam)
            Return Dame_Entero(arrParam(5).Value)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT(ByVal GRUPO As BE_GRUPO)
        Dim arrParam() As OracleParameter = New OracleParameter(5) {}
        Try
            arrParam(0) = New OracleParameter("TX_NOMBRE", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
            arrParam(0).Value = GRUPO.TX_NOMBRE
            arrParam(1) = New OracleParameter("TX_NOMBRE_VISTA", OracleDbType.NVarchar2, 150, ParameterDirection.Input)
            arrParam(1).Value = GRUPO.TX_NOMBRE_VISTA
            arrParam(2) = New OracleParameter("TX_RUTA_DOMINIO", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(2).Value = GRUPO.TX_RUTA_DOMINIO
            arrParam(3) = New OracleParameter("TX_DESCRIPCION", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(3).Value = GRUPO.TX_DESCRIPCION
            arrParam(4) = New OracleParameter("TX_NAT_GUID_GRUPO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(4).Value = GRUPO.TX_NAT_GUID_GRUPO
            arrParam(5) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(5).Value = GRUPO.TX_USU_CRE
            OracleHelper.EjecutarQR("GRUPO_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub ALL_DEL(ByVal GRUPO As BE_GRUPO)
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("TX_USU_CRE", OracleDbType.NVarchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = GRUPO.TX_USU_CRE
            OracleHelper.EjecutarQR("GRUPO_ALL_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Function LST(ByVal CN As OracleConnection, ByVal GRUPO As BE_GRUPO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(CN, "pkg_grupo.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function ID(ByVal cn As OracleConnection, ByVal GRUPO As BE_GRUPO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_GRUPO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = GRUPO.TX_NAT_GUID_GRUPO
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "PKG_GRUPO.ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
