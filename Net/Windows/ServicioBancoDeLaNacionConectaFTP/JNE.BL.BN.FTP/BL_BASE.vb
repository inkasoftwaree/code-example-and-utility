Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Diagnostics
Imports System.Reflection
Imports JNE.DA.BN.FTP
Public Class BL_BASE
    Implements IDisposable
    Private DA_BASE As DA_BASE
    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes

    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If

           

            ' TODO: Liberar su propio estado (objetos no administrados).
            ' TODO: Establecer campos grandes como Null.
        End If
        Me.disposedValue = True
    End Sub
    Public ReadOnly Property TX_CADENA_CONEXION() As String
        Get
            Return DA_BASE.TX_CADENA_CONEXION
        End Get
    End Property

#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

    Public Shared Sub pCloseDR(ByVal cn As OracleConnection, ByVal dr As OracleDataReader)
        If Not dr Is Nothing Then
            If dr.IsClosed = False Then
                dr.Close()
            End If
            dr.Dispose()
            dr = Nothing
        End If
        cn.Close()
        cn.Dispose()
        cn = Nothing
    End Sub

End Class
