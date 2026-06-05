Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_DESCRIPTOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_DESCRIPTOR
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_DESCRIPTOR.TX_DESCRIPTOR
            arrParam(2) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DESCRIPTOR_ADD", arrParam)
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
    ''' <param name="BE_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_DESCRIPTOR.TX_DESCRIPTOR
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DESCRIPTOR_EDIT", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(1).Value = BE_DESCRIPTOR.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DESCRIPTOR_edit_est", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DESCRIPTOR_DEL", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal cn As SqlConnection, ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(0).Value = BE_DESCRIPTOR.TX_DESCRIPTOR
            Return DataHelper.ObtenerDR(cn, "pkg_DESCRIPTOR_lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_DESCRIPTOR">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Value = BE_DESCRIPTOR.ID_DESCRIPTOR
            Return DataHelper.ObtenerDR(cn, "pkg_DESCRIPTOR_id", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="BE_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_ACTIVOS(ByVal cn As SqlConnection, ByVal BE_DESCRIPTOR As BE_DESCRIPTOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(cn, "PKG_DESCRIPTOR_LST_ACTIVOS", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class