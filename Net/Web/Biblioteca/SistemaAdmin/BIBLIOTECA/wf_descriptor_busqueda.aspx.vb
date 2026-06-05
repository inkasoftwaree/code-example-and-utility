Option Strict On
Option Explicit On
Imports UTILITARIO.Funciones, BL, BE
Partial Class wf_descriptor_busqueda
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If hdnBANDERA.Value = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminarDescriptor()
            ElseIf hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarDescriptor(True)
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoDescriptor()
            End If
        End If
    End Sub
    Private Sub pCambiaEstadoDescriptor()
        Dim BL_DESCRIPTOR As New BL_DESCRIPTOR
        Dim BE_DESCRIPTOR As New BE_DESCRIPTOR
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_DESCRIPTOR.ID_DESCRIPTOR = Dame_Entero(IL_ESTADO(0))
            BE_DESCRIPTOR.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_DESCRIPTOR.EDIT_EST(BE_DESCRIPTOR)
            pCargarDescriptor()
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DESCRIPTOR.Dispose()
            BL_DESCRIPTOR = Nothing
            BE_DESCRIPTOR.Dispose()
            BE_DESCRIPTOR = Nothing
        End Try
    End Sub
    Private Sub pEliminarDescriptor()
        Dim BL_DESCRIPTOR As New BL_DESCRIPTOR
        Dim DESCRIPTOR As New BE_DESCRIPTOR
        Try
            DESCRIPTOR.ID_DESCRIPTOR = CType(Me.hdnCODIGO.Value, Integer)
            hdnCODIGO.Value = ""
            BL_DESCRIPTOR.DEL(DESCRIPTOR)
            pCargarDescriptor(True)
            Msg("Se elimino el Descriptor")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DESCRIPTOR.Dispose()
            BL_DESCRIPTOR = Nothing
            DESCRIPTOR.Dispose()
            DESCRIPTOR = Nothing
        End Try
    End Sub
    Private Sub pCargarDescriptor(Optional ByVal FL_BUSCA As Boolean = False)
        'If Dame_Texto(txtTX_DESCRIPTOR.Value) Is Nothing Then Err("Ingrese nombre del Descriptor")
        'If Err() Then Exit Sub
        Dim BE_DESCRIPTOR As New BE_DESCRIPTOR(True)
        Dim BL_DESCRIPTOR As New BL_DESCRIPTOR
        Try
            BE_DESCRIPTOR.TX_DESCRIPTOR = fCambiaMayusculas(txtTX_DESCRIPTOR.Value)
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptDESCRIPTOR, BL_DESCRIPTOR.lst(BE_DESCRIPTOR))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BE_DESCRIPTOR.Dispose()
            BE_DESCRIPTOR = Nothing
            BL_DESCRIPTOR.Dispose()
            BL_DESCRIPTOR = Nothing
        End Try
    End Sub

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarDescriptor()
    End Sub
End Class

