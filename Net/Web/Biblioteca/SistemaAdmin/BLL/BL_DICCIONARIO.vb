Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_DICCIONARIO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	27/01/2010	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_DICCIONARIO
    Inherits BL_BASE
    Dim data As New DA_DICCIONARIO
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   
    ''' </summary>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST() As List(Of BE_TIPO)
        Dim _RESULTADO As New List(Of BE_TIPO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(CN)
            While dr.Read
                Dim _ITEM As New BE_TIPO
                _ITEM.ID_TIPO = Dame_Entero(dr("id_diccionario"))
                _ITEM.TX_TIPO = Dame_Texto(dr("tx_diccionario"))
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
    '''  
    ''' </summary>  
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Sub Actualizar()
        Try
            data.Actualizar()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub


    Public Sub New()
        data = New DA_DICCIONARIO
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class