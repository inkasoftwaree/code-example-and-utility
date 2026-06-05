Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_MATERIAL_DESCRIPTOR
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
Public Class DA_MATERIAL_DESCRIPTOR
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="TR"></param>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal TR As SqlTransaction, ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL_DESCRIPTOR.ID_MATERIAL
            arrParam(2) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("MATERIAL_DESCRIPTOR_add", arrParam)
            Else
                DataHelper.EjecutarQRTx(TR, "MATERIAL_DESCRIPTOR_add", arrParam)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_MATERIAL_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL_DESCRIPTOR.ID_MATERIAL
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("MATERIAL_DESCRIPTOR_edit", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL_DESCRIPTOR.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(2).Value = BE_MATERIAL_DESCRIPTOR.ID_EST_REG
            arrParam(3) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(3).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("MATERIAL_DESCRIPTOR_edit_est", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_MATERIAL"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal TR As SqlTransaction, ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(1) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("MATERIAL_DESCRIPTOR_del", arrParam)
            Else
                DataHelper.EjecutarQRTx(TR, "MATERIAL_DESCRIPTOR_del", arrParam)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal CN As SqlConnection, ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL_DESCRIPTOR.ID_MATERIAL
            Return DataHelper.ObtenerDR(CN, "pkg_MATERIAL_DESCRIPTOR_lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_MATERIAL_DESCRIPTOR">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL_DESCRIPTOR.ID_DESCRIPTOR
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL_DESCRIPTOR.ID_MATERIAL
            Return DataHelper.ObtenerDR(cn, "pkg_MATERIAL_DESCRIPTOR_id", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class