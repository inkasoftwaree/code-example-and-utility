Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_ERROR
    Inherits BL_BASE
    Private data As New DA_ERROR
    Public Sub Agregar(ByVal BE_ERROR As BE_ERROR)
        Try
            data.Agregar(BE_ERROR)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub New()
        data = New DA_ERROR
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class