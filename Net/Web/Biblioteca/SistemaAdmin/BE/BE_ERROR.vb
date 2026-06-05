Option Strict On
Option Explicit On
Public Class BE_ERROR
    Inherits BE_BASE
    Private TX_TIPO_ERROR_ As String
    Private TX_DESCRIPCION_ERROR_ As String
    Public Property TX_TIPO_ERROR() As String
        Get
            Return TX_TIPO_ERROR_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_ERROR_ = Value
        End Set
    End Property
    Public Property TX_DESCRIPCION_ERROR() As String
        Get
            Return TX_DESCRIPCION_ERROR_
        End Get
        Set(ByVal Value As String)
            TX_DESCRIPCION_ERROR_ = Value
        End Set
    End Property
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class