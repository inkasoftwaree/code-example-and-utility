Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_PRESTAMO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_PRESTAMO
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="tr"></param>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal tr As SqlTransaction, ByVal BE_PRESTAMO As BE_PRESTAMO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(5) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_PRESTAMO.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(2) = New SqlParameter("ID_TIPO_PRESTAMO", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(3) = New SqlParameter("FE_PRESTAMO", SqlDbType.Char, 14)
            arrParam(3).Value = BE_PRESTAMO.FE_PRESTAMO
            arrParam(4) = New SqlParameter("FE_RESERVA", SqlDbType.Char, 14)
            arrParam(4).Value = BE_PRESTAMO.FE_RESERVA
            arrParam(5) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(5).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQRTx(tr, "PRESTAMO_ADD", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="tr"></param>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal tr As SqlTransaction, ByVal BE_PRESTAMO As BE_PRESTAMO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(2) = New SqlParameter("ID_TIPO_PRESTAMO", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(3) = New SqlParameter("FE_PRESTAMO", SqlDbType.Char, 14)
            arrParam(3).Value = BE_PRESTAMO.FE_PRESTAMO
            arrParam(4) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(4).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQRTx(tr, "PRESTAMO_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_PRESTAMO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_PRESTAMO As BE_PRESTAMO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO.ID_PRESTAMO
            Return DataHelper.ObtenerDR(cn, "pkg_PRESTAMO_id", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function



    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''
    ''' </summary>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal cn As SqlConnection, ByVal BE_PRESTAMO As BE_PRESTAMO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(5) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(1) = New SqlParameter("FE_PRESTAMO_INI", SqlDbType.Char, 8)
            arrParam(1).Value = BE_PRESTAMO.FE_INICIAL
            arrParam(2) = New SqlParameter("FE_PRESTAMO_FIN", SqlDbType.Char, 8)
            arrParam(2).Value = BE_PRESTAMO.FE_FINAL
            arrParam(3) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(3).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(4) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(4).Value = BE_PRESTAMO.ID_MATERIAL
            Return DataHelper.ObtenerDR(cn, "PKG_PRESTAMO_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class