Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_CLIENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_CLIENTE
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(13) {}
        Try
            arrParam(0) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_CLIENTE.ID_CLIENTE
            arrParam(1) = New SqlParameter("ID_TIPO_CLIENTE", SqlDbType.Int)
            arrParam(1).Value = BE_CLIENTE.ID_TIPO_CLIENTE
            arrParam(2) = New SqlParameter("TX_NOMBRE", SqlDbType.VarChar, 35)
            arrParam(2).Value = BE_CLIENTE.TX_NOMBRE
            arrParam(3) = New SqlParameter("TX_APELLIDO_P", SqlDbType.VarChar, 40)
            arrParam(3).Value = BE_CLIENTE.TX_APELLIDO_P
            arrParam(4) = New SqlParameter("TX_APELLIDO_M", SqlDbType.VarChar, 40)
            arrParam(4).Value = BE_CLIENTE.TX_APELLIDO_M
            arrParam(5) = New SqlParameter("FE_NACIMIENTO", SqlDbType.VarChar, 8)
            arrParam(5).Value = BE_CLIENTE.FE_NACIMIENTO
            arrParam(6) = New SqlParameter("TX_EMAIL", SqlDbType.VarChar, 100)
            arrParam(6).Value = BE_CLIENTE.TX_EMAIL
            arrParam(7) = New SqlParameter("TX_TELEFONO_PERSONAL", SqlDbType.VarChar, 15)
            arrParam(7).Value = BE_CLIENTE.TX_TELEFONO_PERSONAL
            arrParam(8) = New SqlParameter("TX_MOVIL_PERSONAL", SqlDbType.VarChar, 15)
            arrParam(8).Value = BE_CLIENTE.TX_MOVIL_PERSONAL
            arrParam(9) = New SqlParameter("TX_DIRECCION", SqlDbType.VarChar, 250)
            arrParam(9).Value = BE_CLIENTE.TX_DIRECCION
            arrParam(10) = New SqlParameter("ID_IDENTIDAD", SqlDbType.VarChar, 8)
            arrParam(10).Value = BE_CLIENTE.ID_IDENTIDAD
            arrParam(11) = New SqlParameter("TX_USUARIO", SqlDbType.VarChar, 30)
            arrParam(11).Value = BE_CLIENTE.TX_USUARIO
            arrParam(12) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(12).Value = MEE.TX_USUARIO
            arrParam(13) = New SqlParameter("ID_AREA", SqlDbType.Int)
            arrParam(13).Value = BE_CLIENTE.ID_AREA
            DataHelper.EjecutarQR("CLIENTE_ADD", arrParam)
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
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(13) {}
        Try
            arrParam(0) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(0).Value = BE_CLIENTE.ID_CLIENTE
            arrParam(1) = New SqlParameter("ID_TIPO_CLIENTE", SqlDbType.Int)
            arrParam(1).Value = BE_CLIENTE.ID_TIPO_CLIENTE
            arrParam(2) = New SqlParameter("TX_NOMBRE", SqlDbType.VarChar, 35)
            arrParam(2).Value = BE_CLIENTE.TX_NOMBRE
            arrParam(3) = New SqlParameter("TX_APELLIDO_P", SqlDbType.VarChar, 40)
            arrParam(3).Value = BE_CLIENTE.TX_APELLIDO_P
            arrParam(4) = New SqlParameter("TX_APELLIDO_M", SqlDbType.VarChar, 40)
            arrParam(4).Value = BE_CLIENTE.TX_APELLIDO_M
            arrParam(5) = New SqlParameter("FE_NACIMIENTO", SqlDbType.VarChar, 8)
            arrParam(5).Value = BE_CLIENTE.FE_NACIMIENTO
            arrParam(6) = New SqlParameter("TX_EMAIL", SqlDbType.VarChar, 100)
            arrParam(6).Value = BE_CLIENTE.TX_EMAIL
            arrParam(7) = New SqlParameter("TX_TELEFONO_PERSONAL", SqlDbType.VarChar, 15)
            arrParam(7).Value = BE_CLIENTE.TX_TELEFONO_PERSONAL
            arrParam(8) = New SqlParameter("TX_MOVIL_PERSONAL", SqlDbType.VarChar, 15)
            arrParam(8).Value = BE_CLIENTE.TX_MOVIL_PERSONAL
            arrParam(9) = New SqlParameter("TX_DIRECCION", SqlDbType.VarChar, 250)
            arrParam(9).Value = BE_CLIENTE.TX_DIRECCION
            arrParam(10) = New SqlParameter("ID_IDENTIDAD", SqlDbType.VarChar, 8)
            arrParam(10).Value = BE_CLIENTE.ID_IDENTIDAD
            arrParam(11) = New SqlParameter("TX_USUARIO", SqlDbType.VarChar, 30)
            arrParam(11).Value = BE_CLIENTE.TX_USUARIO
            arrParam(12) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(12).Value = MEE.TX_USUARIO
            arrParam(13) = New SqlParameter("ID_AREA", SqlDbType.Int)
            arrParam(13).Value = BE_CLIENTE.ID_AREA
            DataHelper.EjecutarQR("CLIENTE_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(0).Value = BE_CLIENTE.ID_CLIENTE
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(1).Value = BE_CLIENTE.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("CLIENTE_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try

            arrParam(0) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(0).Value = BE_CLIENTE.ID_CLIENTE
            arrParam(1) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("CLIENTE_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal cn As SqlConnection, ByVal BE_CLIENTE As BE_CLIENTE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("TX_NOMBRE", SqlDbType.VarChar, 35)
            arrParam(0).Value = BE_CLIENTE.TX_NOMBRE
            Return DataHelper.ObtenerDR(cn, "PKG_CLIENTE_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_CLIENTE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	10/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal cn As SqlConnection, ByVal BE_CLIENTE As BE_CLIENTE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(0).Value = BE_CLIENTE.ID_CLIENTE
            Return DataHelper.ObtenerDR(cn, "PKG_CLIENTE_ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_ACTIVOS(ByVal cn As SqlConnection, ByVal BE_CLIENTE As BE_CLIENTE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("TX_NOMBRE", SqlDbType.VarChar, 35)
            arrParam(0).Value = BE_CLIENTE.TX_NOMBRE
            Return DataHelper.ObtenerDR(cn, "PKG_CLIENTE_LST_ACTIVOS", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class