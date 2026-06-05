Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.DA.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones
Public Class BL_GRUPO_USUARIO
    Inherits BL_BASE
    Private data As DA_GRUPO_USUARIO
    Public Function ADD(ByVal USUARIO_GRUPO As BE_USUARIO_GRUPO) As Integer
        Try
            Return data.ADD(USUARIO_GRUPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub ALL_DEL(ByVal USUARIO_GRUPO As BE_USUARIO_GRUPO)
        Try
            data.ALL_DEL(USUARIO_GRUPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub New()
        data = New DA_GRUPO_USUARIO
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class