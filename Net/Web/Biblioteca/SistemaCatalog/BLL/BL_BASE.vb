Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class BL_BASE
    Implements IDisposable
    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes
    Private DA_BASE As DA.DA_BASE
    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                DA_BASE.Dispose()
                DA_BASE = Nothing

            End If
            ' TODO: Liberar su propio estado (objetos no administrados).
            ' TODO: Establecer campos grandes como Null.
        End If
        Me.disposedValue = True
    End Sub

#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
        JNE.UTILITARIO.Funciones.ClearMemory()
    End Sub
#End Region

    Public Sub New()
        DA_BASE = New DA.DA_BASE
    End Sub

    Public ReadOnly Property TX_CONEXION() As String
        Get
            Return DA_BASE.TX_ESQUEMA
        End Get
    End Property
    Public Sub pCerrarDR(ByVal cn As OracleConnection, ByVal dr As OracleDataReader)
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
