Option Strict On
Option Explicit On
Imports UTILITARIO.Funciones, BE, BL
Partial Class wf_distribuidor_busqueda
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then

        Else
            If hdnBANDERA.Value = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminaDistribuidor()
            ElseIf hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarDistribuidor(True)
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoDistribuidor()
            End If
        End If
    End Sub
    Private Sub pCambiaEstadoDistribuidor()
        Dim BL_DISTRIBUIDOR As New BL_DISTRIBUIDOR
        Dim BE_DISTRIBUIDOR As New BE_DISTRIBUIDOR
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_DISTRIBUIDOR.ID_DISTRIBUIDOR = Dame_Entero(IL_ESTADO(0))
            BE_DISTRIBUIDOR.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_DISTRIBUIDOR.EDIT_EST(BE_DISTRIBUIDOR)
            pCargarDistribuidor()
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DISTRIBUIDOR.Dispose()
            BL_DISTRIBUIDOR = Nothing
            BE_DISTRIBUIDOR.Dispose()
            BE_DISTRIBUIDOR = Nothing
        End Try
    End Sub
    Private Sub pEliminaDistribuidor()
        Dim BL_DISTRIBUIDOR As New BL_DISTRIBUIDOR
        Dim BE_DISTRIBUIDOR As New BE_DISTRIBUIDOR
        Try
            BE_DISTRIBUIDOR.ID_DISTRIBUIDOR = CType(Me.hdnCODIGO.Value, Integer)
            BL_DISTRIBUIDOR.DEL(BE_DISTRIBUIDOR)
            pCargarDistribuidor()
            Msg("Se elimino el Distribuidor")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DISTRIBUIDOR.Dispose()
            BL_DISTRIBUIDOR = Nothing
            BE_DISTRIBUIDOR.Dispose()
            BE_DISTRIBUIDOR = Nothing
        End Try
    End Sub
    Private Sub pCargarDistribuidor(Optional ByVal FL_BUSCA As Boolean = False)
        'If Dame_Texto(txtTX_DISTRIBUIDOR.Value) Is Nothing Then Err("Ingrese nombre del Descriptor")
        'If Err() Then Exit Sub
        Dim BL_DISTRIBUIDOR As New BL_DISTRIBUIDOR
        Dim BE_DISTRIBUIDOR As New BE_DISTRIBUIDOR
        Try
            BE_DISTRIBUIDOR.TX_DISTRIBUIDOR = fCambiaMayusculas(txtTX_DISTRIBUIDOR.Value)
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptDISTRIBUIDOR, BL_DISTRIBUIDOR.lst(BE_DISTRIBUIDOR))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DISTRIBUIDOR.Dispose()
            BL_DISTRIBUIDOR = Nothing
            BE_DISTRIBUIDOR.Dispose()
            BE_DISTRIBUIDOR = Nothing
        End Try
    End Sub



    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarDistribuidor()
    End Sub
End Class

