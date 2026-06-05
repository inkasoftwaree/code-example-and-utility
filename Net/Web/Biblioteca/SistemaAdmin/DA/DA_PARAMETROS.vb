Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_PARAMETROS
    Inherits DA_BASE

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="NO_RUTA"></param>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	13/11/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Sub BD_COPIA_SEGURIDAD(ByVal NO_RUTA As String)
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            arrParam(0) = New SqlParameter("NO_RUTA", SqlDbType.VarChar, 250)
            arrParam(0).Value = NO_RUTA
            DataHelper.EjecutarQR("BD_COPIA_SEGURIDAD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
End Class
