Option Strict On
Option Explicit On
Public Class BL_VISITA
    Inherits BL_BASE
    Dim data As DA.DA_VISITA
    Public Sub ADD(ByVal ID_PAGINA As Integer)
        Try
            data.ADD(ID_PAGINA)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub New()
        data = New DA.DA_VISITA
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
    End Sub
End Class
