Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.BN.FTP, JNE.DA.BN.FTP
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.BL
''' Class	 : BL_PROCESO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_DETALLE_DATA_TMP
    Inherits BL_BASE
    Private data As New DA_DETALLE_DATA_TMP
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL() As Integer
        Try
            Return data.DEL()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New()
        data = New DA_DETALLE_DATA_TMP
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub


End Class