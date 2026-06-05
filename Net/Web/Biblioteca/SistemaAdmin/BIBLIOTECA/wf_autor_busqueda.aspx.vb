Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE, BL
Partial Class wf_autor_busqueda
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            Me.cbo_tipo.Items.Add(New ListItem(lst_lnk("MEN_CBO_ITEM_0"), "0"))
            Me.cbo_tipo.Items.Add(New ListItem("Persona", "1"))
            Me.cbo_tipo.Items.Add(New ListItem("Entidad", "2"))
        Else
            If hdnBANDERA.Value.Trim.ToUpper = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminaAutor()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarAutor(True)
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoAutor()
            End If
        End If
    End Sub
    Private Sub pCambiaEstadoAutor()
        Dim BL_AUTOR As New BL_AUTOR
        Dim BE_AUTOR As New BE_AUTOR
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_AUTOR.ID_AUTOR = Dame_Entero(IL_ESTADO(0))
            BE_AUTOR.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_AUTOR.EDIT_EST(BE_AUTOR)
            pCargarAutor(True)
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_AUTOR.Dispose()
            BL_AUTOR = Nothing
            BE_AUTOR.Dispose()
            BE_AUTOR = Nothing
        End Try
    End Sub
    Private Sub pEliminaAutor()
        Dim BL_AUTOR As New BL_AUTOR
        Dim BE_AUTOR As New BE_AUTOR
        Try
            BE_AUTOR.ID_AUTOR = Dame_Entero(hdnCODIGO.Value)
            hdnCODIGO.Value = ""
            BL_AUTOR.DEL(BE_AUTOR)
            pCargarAutor()
            Msg("Se elimino el Autor")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_AUTOR.Dispose()
            BL_AUTOR = Nothing
            BE_AUTOR.Dispose()
            BE_AUTOR = Nothing
        End Try
    End Sub

    Private Sub pCargarAutor(Optional ByVal FL_BUSCA As Boolean = False)
        ''If Dame_Texto(txtTX_AUTOR.Value) Is Nothing Then Err("Ingrese nombre del Autor")
        If Err() Then Exit Sub
        Dim BL_AUTOR As New BL_AUTOR
        Dim BE_AUTOR As New BE_AUTOR(True)
        Try
            BE_AUTOR.ID_TIPO_AUTOR = Dame_Entero(cbo_tipo.Value)
            BE_AUTOR.TX_AUTOR = fCambiaMayusculas(txtTX_AUTOR.Value)
            Dim _RESULTADO As List(Of BE.BE_AUTOR) = BL_AUTOR.LST(BE_AUTOR)
            _RESULTADO.Sort(New Sorter(Of BE.BE_AUTOR)("TX_AUTOR ASC"))
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptAUTOR, _RESULTADO)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BE_AUTOR.Dispose()
            BE_AUTOR = Nothing
            BL_AUTOR.Dispose()
            BL_AUTOR = Nothing
        End Try
    End Sub

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarAutor()
    End Sub

End Class


