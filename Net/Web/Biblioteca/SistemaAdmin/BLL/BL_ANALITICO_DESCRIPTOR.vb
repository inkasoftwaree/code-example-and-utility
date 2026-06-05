Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_ANALITICO_DESCRIPTOR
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
Public Class BL_ANALITICO_DESCRIPTOR
    Inherits BL_BASE

    Dim data As New DA_ANALITICO_DESCRIPTOR
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_ANALITICO_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR) As Integer
        Try
            Return data.ADD(Nothing, BE_ANALITICO_DESCRIPTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_ANALITICO_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR) As Integer
        Try
            Return data.DEL(Nothing, BE_ANALITICO_DESCRIPTOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_ANALITICO_DESCRIPTOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal BE_ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR) As List(Of BE_ANALITICO_DESCRIPTOR)
        Dim _RESULTADO As New List(Of BE_ANALITICO_DESCRIPTOR)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST(CN, BE_ANALITICO_DESCRIPTOR)
            While dr.Read
                Dim _ITEM As New BE_ANALITICO_DESCRIPTOR
                _ITEM.ID_DESCRIPTOR = Dame_Entero(dr("ID_DESCRIPTOR"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR"))
                _ITEM.ID_ANALITICO = Dame_Entero(dr("ID_ANALITICO"))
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
        data = New DA_ANALITICO_DESCRIPTOR
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class