Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_MATERIAL_DESCRIPTOR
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
Public Class BL_MATERIAL_DESCRIPTOR
    Inherits BL_BASE
    Dim data As New DA_MATERIAL_DESCRIPTOR
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As Integer
        Try
            Return data.ADD(Nothing, BE_MATERIAL_DESCRIPTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As Integer
        Try
            Return data.EDIT(Nothing, BE_MATERIAL_DESCRIPTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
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
        Try
            Return data.EDIT_EST(BE_MATERIAL_DESCRIPTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_MATERIAL"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Try
            Return data.DEL(Nothing, BE_MATERIAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_MATERIAL_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As List(Of BE_MATERIAL_DESCRIPTOR)
        Dim _RESULTADO As New List(Of BE_MATERIAL_DESCRIPTOR)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(CN, BE_MATERIAL_DESCRIPTOR)
            While dr.Read
                Dim _ITEM As New BE_MATERIAL_DESCRIPTOR
                _ITEM.ID_DESCRIPTOR = Dame_Entero(dr("ID_DESCRIPTOR"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR"))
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
    ''' <param name="BE_MATERIAL_DESCRIPTOR">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal BE_MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR) As BE_MATERIAL_DESCRIPTOR
        Dim MATERIAL_DESCRIPTOR As New BE_MATERIAL_DESCRIPTOR
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.id(cn, BE_MATERIAL_DESCRIPTOR)
            If dr.Read Then
                MATERIAL_DESCRIPTOR.ID_DESCRIPTOR = Dame_Entero(dr("ID_DESCRIPTOR"))
                MATERIAL_DESCRIPTOR.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
            End If
            Return MATERIAL_DESCRIPTOR
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA_MATERIAL_DESCRIPTOR
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class