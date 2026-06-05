Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_DICCIONARIO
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
Public Class DA_DICCIONARIO
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''
    ''' </summary>   
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/01/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal cn As SqlConnection) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(cn, "pkg_diccionario.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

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
    Public Sub Actualizar()
        Try
            DataHelper.EjecutarQR("add_diccio")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

End Class