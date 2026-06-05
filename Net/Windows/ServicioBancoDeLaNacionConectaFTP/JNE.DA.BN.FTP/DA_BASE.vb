Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.UTILITARIO
Imports JNE.UTILITARIO.Encriptar_Desencriptar
Public Class DA_BASE
    Implements IDisposable
    Private OracleHelper_ As Oracle_Entity
    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes
    Private TX_CONEXION_ As String
    Private TX_ESQUEMA_ As String
    Public Const KEY As String = "F0CD66FB-0C83-43c6-8921-901412BABCE1"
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

    Public ReadOnly Property TX_CADENA_CONEXION() As String
        Get
            Return Desencriptar_CN(TX_CONEXION_, KEY)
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

    Public Sub Cambiar_Esquema(ByVal TX_CONEXION__ As String)
        TX_CONEXION_ = TX_CONEXION__
        OracleHelper_ = New Oracle_Entity(TX_CONEXION_, KEY)
    End Sub

    Public Sub New()
        TX_CONEXION_ = "CNBNUSER"
        OracleHelper_ = New Oracle_Entity(TX_CONEXION_, KEY)
    End Sub
    'Public Property TX_ESQUEMA() As String
    '    Get
    '        Return TX_ESQUEMA_
    '    End Get
    '    Set(ByVal Value As String)
    '        TX_ESQUEMA_ = Value
    '        OracleHelper_.TX_ESQUEM = Value
    '    End Set
    'End Property
End Class
