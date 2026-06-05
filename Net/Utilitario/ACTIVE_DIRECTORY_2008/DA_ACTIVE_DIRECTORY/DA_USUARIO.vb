Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones
Public Class DA_USUARIO
    Inherits DA_BASE
    Public Function ADD(ByVal USUARIO As BE_USUARIO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(37) {}
        Try
            arrParam(0) = New OracleParameter("TX_NOMBRE", OracleDbType.NVarchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = USUARIO.TX_NOMBRE
            arrParam(1) = New OracleParameter("TX_INICIALES", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(1).Value = USUARIO.TX_INICIALES
            arrParam(2) = New OracleParameter("TX_APELLIDO", OracleDbType.Char, 40, ParameterDirection.Input)
            arrParam(2).Value = USUARIO.TX_APELLIDO
            arrParam(3) = New OracleParameter("TX_NOM_PRINCIPAL", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(3).Value = USUARIO.TX_NOM_PRINCIPAL
            arrParam(4) = New OracleParameter("TX_POSTAL", OracleDbType.Varchar2, 20, ParameterDirection.Input)
            arrParam(4).Value = USUARIO.TX_POSTAL
            arrParam(5) = New OracleParameter("TX_EMAIL_PERSONAL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(5).Value = USUARIO.TX_EMAIL_PERSONAL
            arrParam(6) = New OracleParameter("TX_DIRECCION_PERSONAL", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(6).Value = USUARIO.TX_DIRECCION_PERSONAL
            arrParam(7) = New OracleParameter("TX_TITULO", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(7).Value = USUARIO.TX_TITULO
            arrParam(8) = New OracleParameter("TX_TELEFONO_PERSONAL", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(8).Value = USUARIO.TX_TELEFONO_PERSONAL
            arrParam(9) = New OracleParameter("TX_TELEFONO_OFICINA", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(9).Value = USUARIO.TX_TELEFONO_OFICINA
            arrParam(10) = New OracleParameter("TX_CELULAR", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(10).Value = USUARIO.TX_CELULAR
            arrParam(11) = New OracleParameter("TX_FAX", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(11).Value = USUARIO.TX_FAX
            arrParam(12) = New OracleParameter("TX_EMAIL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(12).Value = USUARIO.TX_EMAIL
            arrParam(13) = New OracleParameter("TX_URL", OracleDbType.Varchar2, 100, ParameterDirection.Input)
            arrParam(13).Value = USUARIO.TX_URL
            arrParam(14) = New OracleParameter("TX_RUTA_DOMINIO", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(14).Value = USUARIO.TX_RUTA_DOMINIO
            arrParam(15) = New OracleParameter("FE_BLOQUEO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(15).Value = USUARIO.FE_BLOQUEO
            arrParam(16) = New OracleParameter("FE_EXPIRACION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(16).Value = USUARIO.FE_EXPIRACION
            arrParam(17) = New OracleParameter("FE_ULTIMO_ACCESO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(17).Value = USUARIO.FE_ULTIMO_ACCESO
            arrParam(18) = New OracleParameter("FE_ULTIMO_CAMBIO_CLAVE", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(18).Value = USUARIO.FE_ULTIMO_CAMBIO_CLAVE
            arrParam(19) = New OracleParameter("FE_ULTIMA_SALIDA", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(19).Value = USUARIO.FE_ULTIMA_SALIDA
            arrParam(20) = New OracleParameter("TX_NAT_GUID_USUARIO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(20).Value = USUARIO.TX_NAT_GUID_USUARIO
            arrParam(21) = New OracleParameter("FE_INGRESO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(21).Value = USUARIO.FE_INGRESO
            arrParam(22) = New OracleParameter("FE_EDICION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(22).Value = USUARIO.FE_EDICION
            arrParam(23) = New OracleParameter("NU_LOGEADAS", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(23).Value = USUARIO.NU_LOGEADAS
            arrParam(24) = New OracleParameter("NU_CLAVES_INCORRECTAS", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(24).Value = USUARIO.NU_CLAVES_INCORRECTAS
            arrParam(25) = New OracleParameter("TX_DESCRIPCION", OracleDbType.Varchar2, 300, ParameterDirection.Input)
            arrParam(25).Value = USUARIO.TX_DESCRIPCION
            arrParam(26) = New OracleParameter("TX_NAME", OracleDbType.NVarchar2, 200, ParameterDirection.Input)
            arrParam(26).Value = USUARIO.TX_NAME
            arrParam(27) = New OracleParameter("TX_USUARIO", OracleDbType.Char, 30, ParameterDirection.Input)
            arrParam(27).Value = USUARIO.TX_USUARIO
            arrParam(28) = New OracleParameter("ID_TIPO_USUARIO", OracleDbType.Char, 1, ParameterDirection.Input)
            arrParam(28).Value = USUARIO.ID_TIPO_USUARIO
            arrParam(29) = New OracleParameter("ID_USUARIO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(29).Value = USUARIO.ID_USUARIO
            arrParam(30) = New OracleParameter("ID_SEXO", OracleDbType.Char, 1, ParameterDirection.Input)
            arrParam(30).Value = USUARIO.ID_SEXO
            arrParam(31) = New OracleParameter("ID_CONTRATO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(31).Value = USUARIO.ID_CONTRATO
            arrParam(32) = New OracleParameter("ID_ESTADO_CIVIL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(32).Value = USUARIO.ID_ESTADO_CIVIL
            arrParam(33) = New OracleParameter("ID_CARGO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(33).Value = USUARIO.ID_CARGO
            arrParam(34) = New OracleParameter("TX_DNI", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(34).Value = USUARIO.TX_DNI
            arrParam(35) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(35).Value = USUARIO.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(36) = New OracleParameter("ID_PROFESION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(36).Value = USUARIO.ID_PROFESION
            arrParam(37) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(37).Value = USUARIO.TX_USU_CRE
            OracleHelper.EjecutarQR("USUARIO_ADD", arrParam)
            Return Dame_Entero(arrParam(30).Value)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT(ByVal USUARIO As BE_USUARIO)
        Dim arrParam() As OracleParameter = New OracleParameter(36) {}
        Try
            arrParam(0) = New OracleParameter("TX_NOMBRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = USUARIO.TX_NOMBRE
            arrParam(1) = New OracleParameter("TX_INICIALES", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(1).Value = USUARIO.TX_INICIALES
            arrParam(2) = New OracleParameter("TX_APELLIDO", OracleDbType.Char, 40, ParameterDirection.Input)
            arrParam(2).Value = USUARIO.TX_APELLIDO
            arrParam(3) = New OracleParameter("TX_NOM_PRINCIPAL", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(3).Value = USUARIO.TX_NOM_PRINCIPAL
            arrParam(4) = New OracleParameter("TX_POSTAL", OracleDbType.Varchar2, 20, ParameterDirection.Input)
            arrParam(4).Value = USUARIO.TX_POSTAL
            arrParam(5) = New OracleParameter("TX_EMAIL_PERSONAL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(5).Value = USUARIO.TX_EMAIL_PERSONAL
            arrParam(6) = New OracleParameter("TX_DIRECCION_PERSONAL", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(6).Value = USUARIO.TX_DIRECCION_PERSONAL
            arrParam(7) = New OracleParameter("TX_TITULO", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(7).Value = USUARIO.TX_TITULO
            arrParam(8) = New OracleParameter("TX_TELEFONO_PERSONAL", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(8).Value = USUARIO.TX_TELEFONO_PERSONAL
            arrParam(9) = New OracleParameter("TX_TELEFONO_OFICINA", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(9).Value = USUARIO.TX_TELEFONO_OFICINA
            arrParam(10) = New OracleParameter("TX_CELULAR", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(10).Value = USUARIO.TX_CELULAR
            arrParam(11) = New OracleParameter("TX_FAX", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
            arrParam(11).Value = USUARIO.TX_FAX
            arrParam(12) = New OracleParameter("TX_EMAIL", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
            arrParam(12).Value = USUARIO.TX_EMAIL
            arrParam(13) = New OracleParameter("TX_URL", OracleDbType.Varchar2, 200, ParameterDirection.Input)
            arrParam(13).Value = USUARIO.TX_URL
            arrParam(14) = New OracleParameter("TX_RUTA_DOMINIO", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(14).Value = USUARIO.TX_RUTA_DOMINIO
            arrParam(15) = New OracleParameter("FE_BLOQUEO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(15).Value = USUARIO.FE_BLOQUEO
            arrParam(16) = New OracleParameter("FE_EXPIRACION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(16).Value = USUARIO.FE_EXPIRACION
            arrParam(17) = New OracleParameter("FE_ULTIMO_ACCESO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(17).Value = USUARIO.FE_ULTIMO_ACCESO
            arrParam(18) = New OracleParameter("FE_ULTIMO_CAMBIO_CLAVE", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(18).Value = USUARIO.FE_ULTIMO_CAMBIO_CLAVE
            arrParam(19) = New OracleParameter("FE_ULTIMA_SALIDA", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(19).Value = USUARIO.FE_ULTIMA_SALIDA
            arrParam(20) = New OracleParameter("TX_NAT_GUID_USUARIO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(20).Value = USUARIO.TX_NAT_GUID_USUARIO
            arrParam(21) = New OracleParameter("FE_INGRESO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(21).Value = USUARIO.FE_INGRESO
            arrParam(22) = New OracleParameter("FE_EDICION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(22).Value = USUARIO.FE_EDICION
            arrParam(23) = New OracleParameter("NU_LOGEADAS", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(23).Value = USUARIO.NU_LOGEADAS
            arrParam(24) = New OracleParameter("NU_CLAVES_INCORRECTAS", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(24).Value = USUARIO.NU_CLAVES_INCORRECTAS
            arrParam(25) = New OracleParameter("TX_DESCRIPCION", OracleDbType.NVarchar2, 300, ParameterDirection.Input)
            arrParam(25).Value = USUARIO.TX_DESCRIPCION
            arrParam(26) = New OracleParameter("TX_NAME", OracleDbType.NVarchar2, 200, ParameterDirection.Input)
            arrParam(26).Value = USUARIO.TX_NAME
            arrParam(27) = New OracleParameter("TX_USUARIO", OracleDbType.Char, 30, ParameterDirection.Input)
            arrParam(27).Value = USUARIO.TX_USUARIO
            arrParam(28) = New OracleParameter("ID_TIPO_USUARIO", OracleDbType.Char, 1, ParameterDirection.Input)
            arrParam(28).Value = USUARIO.ID_TIPO_USUARIO
            arrParam(29) = New OracleParameter("ID_SEXO", OracleDbType.Char, 1, ParameterDirection.Input)
            arrParam(29).Value = USUARIO.ID_SEXO
            arrParam(30) = New OracleParameter("ID_CONTRATO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(30).Value = USUARIO.ID_CONTRATO
            arrParam(31) = New OracleParameter("ID_ESTADO_CIVIL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(31).Value = USUARIO.ID_ESTADO_CIVIL
            arrParam(32) = New OracleParameter("ID_CARGO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(32).Value = USUARIO.ID_CARGO
            arrParam(33) = New OracleParameter("TX_DNI", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(33).Value = USUARIO.TX_DNI
            arrParam(34) = New OracleParameter("TX_NAT_GUID_UNI_ORGANIZACIONAL", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(34).Value = USUARIO.TX_NAT_GUID_UNI_ORGANIZACIONAL
            arrParam(35) = New OracleParameter("ID_PROFESION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(35).Value = USUARIO.ID_PROFESION
            arrParam(36) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(36).Value = USUARIO.TX_USU_CRE
            OracleHelper.EjecutarQR("USUARIO_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub ALL_DEL(ByVal USUARIO As BE_USUARIO)
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("TX_USU_CRE", OracleDbType.NVarchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = USUARIO.TX_USU_CRE
            OracleHelper.EjecutarQR("USUARIO_ALL_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function ID(ByVal cn As OracleConnection, ByVal USUARIO As BE_USUARIO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_USUARIO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = USUARIO.TX_NAT_GUID_USUARIO
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "PKG_USUARIO.ID ", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT_EST(ByVal USUARIO As BE_USUARIO)
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("TX_NAT_GUID_USUARIO", OracleDbType.Char, 32, ParameterDirection.Input)
            arrParam(0).Value = USUARIO.TX_NAT_GUID_USUARIO
            arrParam(1) = New OracleParameter("ID_EST_REG", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = USUARIO.ID_EST_REG
            arrParam(2) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(2).Value = USUARIO.TX_USU_CRE
            OracleHelper.EjecutarQR("USUARIO_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function LST_ACTIVOS(ByVal cn As OracleConnection, ByVal USUARIO As BE_USUARIO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor)
            arrParam(0).Direction = ParameterDirection.Output
            Return OracleHelper.ObtenerDR(cn, "PKG_USUARIO.LST_ACTIVOS", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
