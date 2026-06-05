Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones
Public Class DA_UNIDAD_ORGANIZACIONAL
    Inherits DA_BASE
    Public Function ADD(ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(7) {}
        Try
            arrParam(0) = New OracleParameter("ID_NIVEL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.ID_NIVEL
            arrParam(1) = New OracleParameter("TX_NOMBRE", OracleDbType.Varchar2, 150, ParameterDirection.Input)
            arrParam(1).Value = UNI_ORGANIZACIONAL.TX_NOMBRE
            arrParam(2) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.InputOutput)
            arrParam(2).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(3) = New OracleParameter("TX_RUTA_DOMINIO", OracleDbType.Varchar2, 300, ParameterDirection.Input)
            arrParam(3).Value = UNI_ORGANIZACIONAL.TX_RUTA_DOMINIO
            arrParam(4) = New OracleParameter("TX_DESCRIPCION", OracleDbType.Varchar2, 300, ParameterDirection.Input)
            arrParam(4).Value = UNI_ORGANIZACIONAL.TX_DESCRIPCION
            arrParam(5) = New OracleParameter("TX_NAT_GUID_PADRE", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(5).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_PADRE
            arrParam(6) = New OracleParameter("ID_UNI_ORGANIZACIONAL", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(6).Value = UNI_ORGANIZACIONAL.ID_UNI_ORGANIZACIONAL
            arrParam(7) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(7).Value = UNI_ORGANIZACIONAL.TX_USU_CRE
            OracleHelper.EjecutarQR("UNI_ORGANIZACIONAL_ADD", arrParam)
            Dame_Entero(arrParam(6).Value)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT(ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Dim arrParam() As OracleParameter = New OracleParameter(6) {}
        Try
            arrParam(0) = New OracleParameter("ID_NIVEL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.ID_NIVEL
            arrParam(1) = New OracleParameter("TX_NOMBRE", OracleDbType.Varchar2, 150, ParameterDirection.Input)
            arrParam(1).Value = UNI_ORGANIZACIONAL.TX_NOMBRE
            arrParam(2) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(2).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(3) = New OracleParameter("TX_RUTA_DOMINIO", OracleDbType.Varchar2, 300, ParameterDirection.Input)
            arrParam(3).Value = UNI_ORGANIZACIONAL.TX_RUTA_DOMINIO
            arrParam(4) = New OracleParameter("TX_DESCRIPCION", OracleDbType.Varchar2, 300, ParameterDirection.Input)
            arrParam(4).Value = UNI_ORGANIZACIONAL.TX_DESCRIPCION
            arrParam(5) = New OracleParameter("TX_NAT_GUID_PADRE", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(5).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_PADRE
            arrParam(6) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(6).Value = UNI_ORGANIZACIONAL.TX_USU_CRE
            OracleHelper.EjecutarQR("UNI_ORGANIZACIONAL_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub SIGLA_EDIT(ByVal cn As Object, ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(1) = New OracleParameter("TX_SIGLA", OracleDbType.Varchar2, 5, ParameterDirection.Input)
            arrParam(1).Value = UNI_ORGANIZACIONAL.TX_SIGLA
            OracleHelper.EjecutarQR("UNI_ORGANIZACIONAL_SIGLA_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Function LST_X_NIVEL(ByVal CN As OracleConnection, ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("ID_NIVEL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.ID_NIVEL
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(CN, "PKG_UNI_ORGANIZACIONAL.LST_X_NIVEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST(ByVal CN As OracleConnection, ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            Return OracleHelper.ObtenerDR(CN, "PKG_UNI_ORGANIZACIONAL.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function ID(ByVal cn As OracleConnection, ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "PKG_UNI_ORGANIZACIONAL.ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT_EST(ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(1) = New OracleParameter("ID_EST_REG", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = UNI_ORGANIZACIONAL.ID_EST_REG
            arrParam(2) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(2).Value = UNI_ORGANIZACIONAL.TX_USU_CRE
            OracleHelper.EjecutarQR("UNI_ORGANIZACIONAL_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub ALL_DEL(ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("TX_USU_CRE", OracleDbType.NVarchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = UNI_ORGANIZACIONAL.TX_USU_CRE
            OracleHelper.EjecutarQR("UNI_ORGANIZACIONAL_ALL_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
End Class
