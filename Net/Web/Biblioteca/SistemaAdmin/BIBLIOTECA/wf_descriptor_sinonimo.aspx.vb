Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones
Imports UTILITARIO
Partial Class wf_descriptor_sinonimo
    Inherits PageBase

    ''' ---------------------------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento del Formulario el cual ejecuta funciones al realizar un refresco de la Pagina
    ''' </summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    '''   	[Jonatan Abregu Chalco]	30/03/2009	Created
    ''' </history>
    ''' ---------------------------------------------------------------------------------------------
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            hdn_id_descriptor.Value = Request("id_descriptor")
            p_Cargar_Grilla()
        Else

        End If
    End Sub

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento que se utiliza para visualizar los Descriptores antiguos
    ''' </summary>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    '''   	[Jonatan Abregu Chalco]	30/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Private Sub p_Cargar_Grilla()
        Dim BL_DESCRIPTOR As New BL.BL_DESCRIPTOR
        Dim DESCRIPTOR As New BE.BE_DESCRIPTOR
        Dim BL_DESCRIPTOR_ANTIGUO As New BL.BL_DESCRIPTOR_ANTIGUO
        Dim DESCRIPTOR_ANTIGUO As New BE.BE_DESCRIPTOR_ANTIGUO
        Try
            DESCRIPTOR.ID_DESCRIPTOR = CType(hdn_id_descriptor.Value, Integer)
            DESCRIPTOR = CType(BL_DESCRIPTOR.id(DESCRIPTOR), BE.BE_DESCRIPTOR)
            DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR = CType(hdn_id_descriptor.Value, Integer)
            Dim LST_DESCRIPTOR_ANTIGUO As List(Of BE.BE_DESCRIPTOR_ANTIGUO) = BL_DESCRIPTOR_ANTIGUO.lst(DESCRIPTOR_ANTIGUO)
            dgr_descriptor_antiguo.DataSource = LST_DESCRIPTOR_ANTIGUO
            dgr_descriptor_antiguo.DataBind()
            dgr_descriptor_antiguo.Caption = DESCRIPTOR.TX_DESCRIPTOR
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DESCRIPTOR_ANTIGUO.Dispose()
            BL_DESCRIPTOR_ANTIGUO = Nothing
            DESCRIPTOR_ANTIGUO.Dispose()
            DESCRIPTOR_ANTIGUO = Nothing
            BL_DESCRIPTOR.Dispose()
            BL_DESCRIPTOR = Nothing
            DESCRIPTOR.Dispose()
            DESCRIPTOR = Nothing
        End Try
    End Sub
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    '''   	[Jonatan Abregu Chalco]	30/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Private Sub dgr_descriptor_antiguo_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.DataGridCommandEventArgs) Handles dgr_descriptor_antiguo.ItemCommand
        If e.CommandName = "Add" Then
            Dim BL_DESCRIPTOR_ANTIGUO As New BL.BL_DESCRIPTOR_ANTIGUO
            Dim DESCRIPTOR_ANTIGUO As New BE.BE_DESCRIPTOR_ANTIGUO
            Try
                If CType(e.Item.FindControl("txt_descriptor_antiguo_n"), System.Web.UI.HtmlControls.HtmlInputText).Value.Trim.Length = 0 Then
                    pError.InnerText = "Por favor ingrese nombre del descriptor antiguo"
                    Exit Sub
                End If
                DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR = CType(Me.hdn_id_descriptor.Value, Integer)
                DESCRIPTOR_ANTIGUO.TX_DESCRIPTOR_ANTIGUO = CType(e.Item.FindControl("txt_descriptor_antiguo_n"), System.Web.UI.HtmlControls.HtmlInputText).Value.Trim
                Dim nu_resultado As Integer = BL_DESCRIPTOR_ANTIGUO.ADD(DESCRIPTOR_ANTIGUO)
                p_Cargar_Grilla()
            Catch ex As Exception
                ShowErrorMessage(ex)
            Finally
                BL_DESCRIPTOR_ANTIGUO.Dispose()
                BL_DESCRIPTOR_ANTIGUO = Nothing
                DESCRIPTOR_ANTIGUO.Dispose()
                DESCRIPTOR_ANTIGUO = Nothing
            End Try
        ElseIf e.CommandName = "Update" Then
            If CType(e.Item.FindControl("txt_descriptor_antiguo_e"), System.Web.UI.HtmlControls.HtmlInputText).Value.Trim.Length = 0 Then
                pError.InnerText = "Por favor ingrese nombre"
                Exit Sub
            End If
            Dim BL_DESCRIPTOR_ANTIGUO As New BL.BL_DESCRIPTOR_ANTIGUO
            Dim DESCRIPTOR_ANTIGUO As New BE.BE_DESCRIPTOR_ANTIGUO
            Try
                DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR_ANTIGUO = Convert.ToInt32(dgr_descriptor_antiguo.DataKeys(e.Item.ItemIndex))
                DESCRIPTOR_ANTIGUO.TX_DESCRIPTOR_ANTIGUO = CType(e.Item.FindControl("txt_descriptor_antiguo_e"), System.Web.UI.HtmlControls.HtmlInputText).Value
                Dim nu_resultado As Integer = BL_DESCRIPTOR_ANTIGUO.EDIT(DESCRIPTOR_ANTIGUO)
                dgr_descriptor_antiguo.EditItemIndex = -1
                p_Cargar_Grilla()
            Catch ex As Exception
                ShowErrorMessage(ex)
            Finally
                BL_DESCRIPTOR_ANTIGUO.Dispose()
                BL_DESCRIPTOR_ANTIGUO = Nothing
                DESCRIPTOR_ANTIGUO.Dispose()
                DESCRIPTOR_ANTIGUO = Nothing
            End Try
        End If
    End Sub

    Private Sub dgr_descriptor_antiguo_EditCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.DataGridCommandEventArgs) Handles dgr_descriptor_antiguo.EditCommand
        Try
            dgr_descriptor_antiguo.EditItemIndex = e.Item.ItemIndex
            p_Cargar_Grilla()
        Catch ex As Exception
            ShowErrorMessage(ex)
        End Try
    End Sub

    Private Sub dgr_descriptor_antiguo_CancelCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.DataGridCommandEventArgs) Handles dgr_descriptor_antiguo.CancelCommand
        Try
            dgr_descriptor_antiguo.EditItemIndex = -1
            p_Cargar_Grilla()
        Catch ex As Exception
            ShowErrorMessage(ex)
        End Try
    End Sub
End Class
