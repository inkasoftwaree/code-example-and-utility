Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Public Class DA_VISITA
    Inherits DA_BASE
    Public Sub ADD(ByVal ID_PAGINA As Integer)
        Cambiar_Esquema("CNVISITA")
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("ID_PAGINA", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = ID_PAGINA
            OracleHelper.EjecutarQR("VISITA_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
End Class
