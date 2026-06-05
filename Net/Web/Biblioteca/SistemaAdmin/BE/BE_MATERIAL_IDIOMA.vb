Option Strict On
Option Explicit On
Public Class BE_MATERIAL_IDIOMA
    Inherits BE_BASE
    Private ID_IDIOMA_ As Integer
    Property ID_IDIOMA() As Integer
        Get
            Return ID_IDIOMA_
        End Get
        Set(ByVal Value As Integer)
            ID_IDIOMA_ = Value
        End Set
    End Property
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
End Class