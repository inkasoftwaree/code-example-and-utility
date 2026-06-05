Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_PARAMETRO
    Inherits BL_BASE
    Dim data As DA_PARAMETROS
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="NO_RUTA"></param>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	13/11/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Sub BD_COPIA_SEGURIDAD(ByVal NO_RUTA As String)
        Try
            data.BD_COPIA_SEGURIDAD(NO_RUTA)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub New()
        data = New DA_PARAMETROS
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class