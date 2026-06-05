Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports UTILITARIO.Funciones, BE, DA
Imports System.Web.UI.Page
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_AUTOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_AUTOR
    Inherits BL_BASE
    Private data As New DA_AUTOR
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_AUTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_AUTOR As BE_AUTOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheAutor")
            Return data.ADD(Nothing, BE_AUTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_AUTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal BE_AUTOR As BE_AUTOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheAutor")
            Return data.EDIT(Nothing, BE_AUTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_AUTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_AUTOR As BE_AUTOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheAutor")
            Return data.EDIT_EST(BE_AUTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_AUTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_AUTOR As BE_AUTOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheAutor")
            Return data.DEL(Nothing, BE_AUTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_AUTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal BE_AUTOR As BE_AUTOR) As List(Of BE_AUTOR)
        Dim _RESULTADO As New List(Of BE_AUTOR)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(cn, BE_AUTOR)
            While dr.Read
                Dim _ITEM As New BE_AUTOR
                _ITEM.ID_AUTOR = Dame_Entero(dr("ID_AUTOR"))
                _ITEM.TX_AUTOR = Dame_Texto(dr("TX_AUTOR"))
                _ITEM.ID_TIPO_AUTOR = Dame_Entero(dr("ID_TIPO_AUTOR"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.TX_COMENTARIO = Dame_Texto(dr("TX_COMENTARIO"))
                _ITEM.FE_NACIMIENTO = Dame_Texto(dr("FE_NACIMIENTO"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.QT_MATERIALES = Dame_Entero(dr("QT_MATERIALES"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_AUTOR">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal BE_AUTOR As BE_AUTOR) As BE_AUTOR
        Dim AUTOR As New BE_AUTOR
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(cn, BE_AUTOR)
            If dr.Read Then
                AUTOR.ID_AUTOR = Dame_Entero(dr("ID_AUTOR"))
                AUTOR.TX_AUTOR = Dame_Texto(dr("TX_AUTOR"))
                AUTOR.ID_TIPO_AUTOR = Dame_Entero(dr("ID_TIPO_AUTOR"))
                AUTOR.TX_URL = Dame_Texto(dr("TX_URL"))
                AUTOR.TX_COMENTARIO = Dame_Texto(dr("TX_COMENTARIO"))
                AUTOR.FE_NACIMIENTO = Dame_Texto(dr("FE_NACIMIENTO"))
            End If
            Return AUTOR
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="BE_AUTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst_activos(ByVal BE_AUTOR As BE_AUTOR) As List(Of BE_AUTOR)
        Dim _RESULTADO As New List(Of BE_AUTOR)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_ACTIVOS(cn, BE_AUTOR)
            While dr.Read
                Dim _ITEM As New BE_AUTOR
                _ITEM.ID_AUTOR = Dame_Entero(dr("ID_AUTOR"))
                _ITEM.TX_AUTOR = Dame_Texto(dr("TX_AUTOR"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function


    Public Sub New()
        data = New DA_AUTOR
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class


