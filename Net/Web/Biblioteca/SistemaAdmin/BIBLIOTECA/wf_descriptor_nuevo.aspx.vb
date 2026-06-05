Option Strict On
Option Explicit On 
Imports System.Web.UI.WebControls
Imports UTILITARIO.Funciones
Partial Class wf_descriptor_nuevo
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            EstadoPag(Request("estadoPag"))
            hdnID_DESCRIPTOR.Value = Dame_Texto(Request("ID_DESCRIPTOR"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarDescriptor()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarDescriptor()
            End If
        End If
    End Sub

    Private Sub pGrabarDescriptor()
        Dim BL_DESCRIPTOR As New BL.BL_DESCRIPTOR
        Dim BE_DESCRIPTOR As New BE.BE_DESCRIPTOR
        Try
            BE_DESCRIPTOR.ID_DESCRIPTOR = Dame_Entero(hdnID_DESCRIPTOR.Value)
            BE_DESCRIPTOR.TX_DESCRIPTOR = txtTX_DESCRIPTOR.Value
            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_DESCRIPTOR.Value = Dame_Texto(BL_DESCRIPTOR.ADD(BE_DESCRIPTOR))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_DESCRIPTOR.EDIT(BE_DESCRIPTOR)
            End If
            pConfirmacion("wf_descriptor_nuevo.aspx?ID_DESCRIPTOR=" & hdnID_DESCRIPTOR.Value & "&estadoPag=2", "Se grabo el Descriptor", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DESCRIPTOR.Dispose()
            BL_DESCRIPTOR = Nothing
            BE_DESCRIPTOR.Dispose()
            BE_DESCRIPTOR = Nothing
        End Try
    End Sub

    Private Sub pCargarDescriptor()
        Dim BL_DESCRIPTOR As New BL.BL_DESCRIPTOR
        Dim BE_DESCRIPTOR As New BE.BE_DESCRIPTOR
        Try
            BE_DESCRIPTOR.ID_DESCRIPTOR = Dame_Entero(hdnID_DESCRIPTOR.Value)
            BE_DESCRIPTOR = BL_DESCRIPTOR.id(BE_DESCRIPTOR)
            hdnID_DESCRIPTOR.Value = Dame_Texto(BE_DESCRIPTOR.ID_DESCRIPTOR)
            txtTX_DESCRIPTOR.Value = Dame_Texto(BE_DESCRIPTOR.TX_DESCRIPTOR)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DESCRIPTOR.Dispose()
            BL_DESCRIPTOR = Nothing
            BE_DESCRIPTOR.Dispose()
            BE_DESCRIPTOR = Nothing
        End Try

    End Sub

End Class

