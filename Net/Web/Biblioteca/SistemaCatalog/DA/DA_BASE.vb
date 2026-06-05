Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.UTILITARIO.Encriptar_Desencriptar
Imports JNE.UTILITARIO
Public Class DA_BASE
    Implements IDisposable
    Private OracleHelper_ As Oracle_Entity
    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes
    Public Const KEY As String = "F0CD66FB-0C83-43c6-8921-901412BABCE1" 'Clave para la Encriptar/Descencriptar la cadena de Conexion
    Private TX_ESQUEMA_ As String
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                OracleHelper_.Dispose()
                OracleHelper_ = Nothing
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
    End Sub
#End Region
    Public ReadOnly Property TX_ESQUEMA() As String
        Get
            Return Desencriptar_CN(TX_ESQUEMA_, KEY)
        End Get

    End Property
    Public Property OracleHelper() As Oracle_Entity
        Get
            Return OracleHelper_
        End Get
        Set(ByVal Value As Oracle_Entity)
            OracleHelper_ = Value
        End Set
    End Property
    Public Sub Cambiar_Esquema(ByVal TX_ESQUEMA__ As String)
        TX_ESQUEMA_ = TX_ESQUEMA__
        OracleHelper_ = New Oracle_Entity(TX_ESQUEMA_, KEY)
    End Sub
    Public Sub New()
        TX_ESQUEMA_ = "CNCEDIE"
        OracleHelper_ = New Oracle_Entity(TX_ESQUEMA_, KEY)
    End Sub
End Class

