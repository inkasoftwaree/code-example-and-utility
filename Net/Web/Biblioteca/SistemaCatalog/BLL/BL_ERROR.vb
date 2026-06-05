Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
Public Class BL_ERROR
    Inherits BL_BASE
    Private data As New DA.DA_ERROR
    Public Sub Agregar(ByVal BE_ERROR As BE.BE_ERROR)
        Try
            data.Agregar(BE_ERROR)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub New()
        data = New DA.DA_ERROR
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class