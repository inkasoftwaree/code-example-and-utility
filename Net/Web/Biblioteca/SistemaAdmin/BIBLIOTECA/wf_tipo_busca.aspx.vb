Option Strict On
Option Explicit On 
Imports System.Web.UI.WebControls
Imports UTILITARIO.Funciones, BE, BL
Partial Class wf_tipo_busca
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            hdnID_GRUPO.Value = Dame_Texto(Request("ID_GRUPO"))
            pCargarGrupo()
            'cbo_Tabla.Items.Add(New ListItem("<<-Selección->>", "0"))
            'cbo_Tabla.Items.Add(New ListItem("Formato Material", "1"))
            'cbo_Tabla.Items.Add(New ListItem("Idioma", "2"))
            'cbo_Tabla.Items.Add(New ListItem("Forma de Aquisicion", "3"))
            'cbo_Tabla.Items.Add(New ListItem("Periodicidad", "4"))
            'cbo_Tabla.Items.Add(New ListItem("Areas", "5"))
            'cbo_Tabla.Items.Add(New ListItem("Paises", "11"))
            'cbo_Tabla.SelectedIndex = 0
            'cbo_Tabla.DataBind()

        Else
            If hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarTipos(True)
            ElseIf hdnBANDERA.Value = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminaTipo()
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoTipo()
            ElseIf hdnBANDERA.Value = "ACTUALIZARDEFAULT" Then
                hdnBANDERA.Value = ""
                pCambiaDefault()
            End If
        End If
    End Sub

    Public Sub pCargarTipos(Optional ByVal FL_BUSCA As Boolean = False)
        'If Dame_Texto(txtTX_TIPO.Value) Is Nothing Then Err("Ingrese Nombre")
        'If Err() Then Exit Sub
        Dim BL_TIPO As New BL_TIPO
        Dim BE_TIPO As New BE_TIPO
        Try
            BE_TIPO.ID_GRUPO = Dame_Entero(hdnID_GRUPO.Value)
            BE_TIPO.TX_TIPO = fCambiaMayusculas(txtTX_TIPO.Value)
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptTIPO, BL_TIPO.lst(BE_TIPO))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
        End Try
    End Sub
    Private Sub pEliminaTipo()
        Dim BL_TIPO As New BL_TIPO
        Dim BE_TIPO As New BE_TIPO
        Try
            BE_TIPO.ID_TIPO = Dame_Entero(hdnCODIGO.Value)
            hdnCODIGO.Value = ""
            BL_TIPO.DEL(BE_TIPO)
            pCargarTipos()
            Msg("Se elimino el registro")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
        End Try
    End Sub
    Private Sub pCargarGrupo()
        Dim BL_TIPO As New BL_TIPO
        Try
            capTITULO.InnerText = "Gestionar " & BL_TIPO.fNombreGrupo(Dame_Entero(hdnID_GRUPO.Value))
            tdNombre.InnerText = BL_TIPO.fNombreGrupo(Dame_Entero(hdnID_GRUPO.Value))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
        End Try
    End Sub

    Private Sub pCambiaEstadoTipo()
        Dim BL_TIPO As New BL_TIPO
        Dim BE_TIPO As New BE_TIPO
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_TIPO.ID_TIPO = Dame_Entero(IL_ESTADO(0))
            BE_TIPO.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_TIPO.EDIT_EST(BE_TIPO)
            pCargarTipos()
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
        End Try
    End Sub

    Private Sub Pager1_pager_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarTipos()
    End Sub
    Private Sub pCambiaDefault()
        Dim BL_TIPO As New BL_TIPO
        Dim BE_TIPO As New BE_TIPO
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(System.Convert.ToChar("X"))
            BE_TIPO.ID_GRUPO = Dame_Entero(hdnID_GRUPO.Value)
            BE_TIPO.ID_TIPO = Dame_Entero(IL_ESTADO(0))
            BE_TIPO.FL_DEFAULT = Dame_Texto(IL_ESTADO(1))
            BL_TIPO.SET_DEFAULT(BE_TIPO)
            pCargarTipos()
            Msg("Se Actualizo el Default")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
        End Try
    End Sub
End Class

