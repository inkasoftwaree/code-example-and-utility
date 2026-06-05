Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_CLIENTE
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
Public Class BL_CLIENTE
    Inherits BL_BASE
    Dim data As New DA_CLIENTE
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheCliente")
            Return data.ADD(Nothing, BE_CLIENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheCliente")
            Return data.EDIT(Nothing, BE_CLIENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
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
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheCliente")
            Return data.EDIT_EST(BE_CLIENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_CLIENTE As BE_CLIENTE) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheCliente")
            Return data.DEL(Nothing, BE_CLIENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal BE_CLIENTE As BE_CLIENTE) As List(Of BE_CLIENTE)
        Dim _RESULTADO As New List(Of BE_CLIENTE)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(CN, BE_CLIENTE)
            While dr.Read
                Dim _ITEM As New BE_CLIENTE
                _ITEM.ID_CLIENTE = Dame_Entero(dr("ID_CLIENTE"))
                _ITEM.ID_TIPO_CLIENTE = Dame_Entero(dr("ID_TIPO_CLIENTE"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_APELLIDO_P = Dame_Texto(dr("TX_APELLIDO_P"))
                _ITEM.TX_APELLIDO_M = Dame_Texto(dr("TX_APELLIDO_M"))
                _ITEM.FE_NACIMIENTO = Dame_Texto(dr("FE_NACIMIENTO"))
                _ITEM.TX_EMAIL = Dame_Texto(dr("TX_EMAIL"))
                _ITEM.TX_TELEFONO_PERSONAL = Dame_Texto(dr("TX_TELEFONO_PERSONAL"))
                _ITEM.TX_MOVIL_PERSONAL = Dame_Texto(dr("TX_MOVIL_PERSONAL"))
                _ITEM.TX_DIRECCION = Dame_Texto(dr("TX_DIRECCION"))
                _ITEM.ID_IDENTIDAD = Dame_Texto(dr("ID_IDENTIDAD"))
                _ITEM.TX_USUARIO = Dame_Texto(dr("TX_USUARIO"))
                _ITEM.ID_AREA = Dame_Entero(dr("ID_AREA"))
                _ITEM.TX_AREA = Dame_Texto(dr("TX_AREA"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_CLIENTE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal BE_CLIENTE As BE_CLIENTE) As BE_CLIENTE
        Dim _ITEM As New BE_CLIENTE
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.id(cn, BE_CLIENTE)
            If dr.Read Then
                _ITEM.ID_CLIENTE = Dame_Entero(dr("ID_CLIENTE"))
                _ITEM.ID_TIPO_CLIENTE = Dame_Entero(dr("ID_TIPO_CLIENTE"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_APELLIDO_P = Dame_Texto(dr("TX_APELLIDO_P"))
                _ITEM.TX_APELLIDO_M = Dame_Texto(dr("TX_APELLIDO_M"))
                _ITEM.FE_NACIMIENTO = Dame_Texto(dr("FE_NACIMIENTO"))
                _ITEM.TX_EMAIL = Dame_Texto(dr("TX_EMAIL"))
                _ITEM.TX_TELEFONO_PERSONAL = Dame_Texto(dr("TX_TELEFONO_PERSONAL"))
                _ITEM.TX_MOVIL_PERSONAL = Dame_Texto(dr("TX_MOVIL_PERSONAL"))
                _ITEM.TX_DIRECCION = Dame_Texto(dr("TX_DIRECCION"))
                _ITEM.ID_IDENTIDAD = Dame_Texto(dr("ID_IDENTIDAD"))
                _ITEM.TX_USUARIO = Dame_Texto(dr("TX_USUARIO"))
                _ITEM.ID_AREA = Dame_Entero(dr("ID_AREA"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros activos
    ''' </summary>
    ''' <param name="BE_CLIENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	10/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_ACTIVOS(ByVal BE_CLIENTE As BE_CLIENTE) As List(Of BE_CLIENTE)
        Dim _RESULTADO As New List(Of BE_CLIENTE)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_ACTIVOS(CN, BE_CLIENTE)
            While dr.Read
                Dim _ITEM As New BE_CLIENTE
                _ITEM.ID_CLIENTE = Dame_Entero(dr("ID_CLIENTE"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_APELLIDO_P = Dame_Texto(dr("TX_APELLIDO_P"))
                _ITEM.TX_APELLIDO_M = Dame_Texto(dr("TX_APELLIDO_M"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function
    Public Sub New()
        data = New DA_CLIENTE
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class
