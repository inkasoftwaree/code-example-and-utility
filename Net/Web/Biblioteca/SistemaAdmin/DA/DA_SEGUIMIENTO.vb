Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_SEGUIMIENTO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_SEGUIMIENTO
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(14) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_SEGUIMIENTO.ID_SEGUIMIENTO
            arrParam(1) = New SqlParameter("NU_ORDEN_COMPRA", SqlDbType.Int)
            arrParam(1).Value = BE_SEGUIMIENTO.NU_ORDEN_COMPRA
            arrParam(2) = New SqlParameter("NU_MONTO", SqlDbType.Decimal)
            arrParam(2).Value = BE_SEGUIMIENTO.NU_MONTO
            arrParam(3) = New SqlParameter("FE_ORDEN_COMPRA", SqlDbType.VarChar, 8)
            arrParam(3).Value = BE_SEGUIMIENTO.FE_ORDEN_COMPRA
            arrParam(4) = New SqlParameter("TX_DOCUMENTO", SqlDbType.VarChar, 100)
            arrParam(4).Value = BE_SEGUIMIENTO.TX_DOCUMENTO
            arrParam(5) = New SqlParameter("FE_DOCUMENTO", SqlDbType.VarChar, 8)
            arrParam(5).Value = BE_SEGUIMIENTO.FE_DOCUMENTO
            arrParam(6) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(6).Value = MEE.TX_USUARIO
            arrParam(7) = New SqlParameter("ID_EDITORIAL", SqlDbType.Int)
            arrParam(7).Value = BE_SEGUIMIENTO.ID_EDITORIAL
            arrParam(8) = New SqlParameter("TX_OBSERVACION", SqlDbType.VarChar, 250)
            arrParam(8).Value = BE_SEGUIMIENTO.TX_OBSERVACION
            arrParam(9) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(9).Value = BE_SEGUIMIENTO.ID_DISTRIBUIDOR
            arrParam(10) = New SqlParameter("TX_FACTURA", SqlDbType.VarChar, 30)
            arrParam(10).Value = BE_SEGUIMIENTO.TX_FACTURA
            arrParam(11) = New SqlParameter("FE_FACTURA", SqlDbType.Char, 8)
            arrParam(11).Value = BE_SEGUIMIENTO.FE_FACTURA
            arrParam(12) = New SqlParameter("FL_CAJA_CHICA", SqlDbType.Char, 1)
            arrParam(12).Value = BE_SEGUIMIENTO.FL_CAJA_CHICA
            arrParam(13) = New SqlParameter("ID_TIPO_DOCUMENTO", SqlDbType.Int)
            arrParam(13).Value = BE_SEGUIMIENTO.ID_TIPO_DOCUMENTO
            arrParam(14) = New SqlParameter("ID_FORMA_ADQUISICION", SqlDbType.Int)
            arrParam(14).Value = BE_SEGUIMIENTO.ID_FORMA_ADQUISICION
            DataHelper.EjecutarQR("SEGUIMIENTO_add", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(14) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO.ID_SEGUIMIENTO
            arrParam(1) = New SqlParameter("NU_ORDEN_COMPRA", SqlDbType.Int)
            arrParam(1).Value = BE_SEGUIMIENTO.NU_ORDEN_COMPRA
            arrParam(2) = New SqlParameter("NU_MONTO", SqlDbType.Decimal)
            arrParam(2).Value = BE_SEGUIMIENTO.NU_MONTO
            arrParam(3) = New SqlParameter("FE_ORDEN_COMPRA", SqlDbType.VarChar, 8)
            arrParam(3).Value = BE_SEGUIMIENTO.FE_ORDEN_COMPRA
            arrParam(4) = New SqlParameter("TX_DOCUMENTO", SqlDbType.VarChar, 100)
            arrParam(4).Value = BE_SEGUIMIENTO.TX_DOCUMENTO
            arrParam(5) = New SqlParameter("FE_DOCUMENTO", SqlDbType.VarChar, 8)
            arrParam(5).Value = BE_SEGUIMIENTO.FE_DOCUMENTO
            arrParam(6) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(6).Value = MEE.TX_USUARIO
            arrParam(7) = New SqlParameter("ID_EDITORIAL", SqlDbType.Int)
            arrParam(7).Value = BE_SEGUIMIENTO.ID_EDITORIAL
            arrParam(8) = New SqlParameter("TX_OBSERVACION", SqlDbType.VarChar, 250)
            arrParam(8).Value = BE_SEGUIMIENTO.TX_OBSERVACION
            arrParam(9) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(9).Value = BE_SEGUIMIENTO.ID_DISTRIBUIDOR
            arrParam(10) = New SqlParameter("TX_FACTURA", SqlDbType.VarChar, 30)
            arrParam(10).Value = BE_SEGUIMIENTO.TX_FACTURA
            arrParam(11) = New SqlParameter("FE_FACTURA", SqlDbType.Char, 8)
            arrParam(11).Value = BE_SEGUIMIENTO.FE_FACTURA
            arrParam(12) = New SqlParameter("FL_CAJA_CHICA", SqlDbType.Char, 1)
            arrParam(12).Value = BE_SEGUIMIENTO.FL_CAJA_CHICA
            arrParam(13) = New SqlParameter("ID_TIPO_DOCUMENTO", SqlDbType.Int)
            arrParam(13).Value = BE_SEGUIMIENTO.ID_TIPO_DOCUMENTO
            arrParam(14) = New SqlParameter("ID_FORMA_ADQUISICION", SqlDbType.Int)
            arrParam(14).Value = BE_SEGUIMIENTO.ID_FORMA_ADQUISICION
            DataHelper.EjecutarQR("SEGUIMIENTO_edit", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_SEGUIMIENTO.ID_SEGUIMIENTO
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(1).Value = BE_SEGUIMIENTO.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("SEGUIMIENTO_edit_est", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_SEGUIMIENTO.ID_SEGUIMIENTO
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("SEGUIMIENTO_del", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(7) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("ID_MATERIAL_INI", SqlDbType.Int)
            arrParam(1).Value = BE_SEGUIMIENTO.ID_MATERIAL_INI
            arrParam(2) = New SqlParameter("ID_MATERIAL_FIN", SqlDbType.Int)
            arrParam(2).Value = BE_SEGUIMIENTO.ID_MATERIAL_FIN
            arrParam(3) = New SqlParameter("TX_TITULO_MATERIAL", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_SEGUIMIENTO.TX_TITULO_MATERIAL
            arrParam(4) = New SqlParameter("TX_SIGNATURA_MATERIAL", SqlDbType.VarChar, 60)
            arrParam(4).Value = BE_SEGUIMIENTO.TX_SIGNATURA_MATERIAL
            arrParam(5) = New SqlParameter("FE_DOCUMENTO_INI", SqlDbType.Char, 8)
            arrParam(5).Value = BE_SEGUIMIENTO.FE_DOCUMENTO_INI
            arrParam(6) = New SqlParameter("FE_DOCUMENTO_FIN", SqlDbType.Char, 8)
            arrParam(6).Value = BE_SEGUIMIENTO.FE_DOCUMENTO_FIN
            Return DataHelper.ObtenerDR(cn, "PKG_SEGUIMIENTO.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO.ID_SEGUIMIENTO
            Return DataHelper.ObtenerDR(cn, "pkg_SEGUIMIENTO.id", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros por Material
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_MATERIAL(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO.ID_MATERIAL
            Return DataHelper.ObtenerDR(cn, "PKG_SEGUIMIENTO.LST_X_MATERIAL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class