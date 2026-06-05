Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones
Imports UTILITARIO
Partial Class wf_autor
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
            EstadoPag(Request("estadoPag"))
            hdnID_AUTOR.Value = Dame_Texto(Request("ID_AUTOR"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarAutor()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarAutor()
            End If
        End If
    End Sub

    Private Sub pCargarAutor()
        Dim BL_AUTOR As New BL.BL_AUTOR
        Dim BE_AUTOR As New BE.BE_AUTOR
        Try
            BE_AUTOR.ID_AUTOR = Dame_Entero(hdnID_AUTOR.Value)
            BE_AUTOR = BL_AUTOR.ID(BE_AUTOR)
            txtTX_AUTOR.Value = BE_AUTOR.TX_AUTOR
            txtTX_COMENTARIO.Value = BE_AUTOR.TX_COMENTARIO
            txtFE_NACIMIENTO.Value = Fecha(BE_AUTOR.FE_NACIMIENTO)
            txt_TX_URL.Value = BE_AUTOR.TX_URL
            Me.cbo_tipo_autor.Value = Dame_Texto(BE_AUTOR.ID_TIPO_AUTOR)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_AUTOR.Dispose()
            BL_AUTOR = Nothing
            BE_AUTOR.Dispose()
            BE_AUTOR = Nothing
        End Try
    End Sub

    Private Sub pGrabarAutor()
        Dim BL_AUTOR As New BL.BL_AUTOR
        Dim BE_AUTOR As New BE.BE_AUTOR
        If txtTX_AUTOR.Value.Trim.Length = 0 Then Exit Sub
        Try
            BE_AUTOR.ID_AUTOR = Dame_Entero(hdnID_AUTOR.Value)
            BE_AUTOR.TX_COMENTARIO = txtTX_COMENTARIO.Value
            BE_AUTOR.TX_AUTOR = txtTX_AUTOR.Value
            BE_AUTOR.ID_TIPO_AUTOR = Dame_Entero(cbo_tipo_autor.Value)
            BE_AUTOR.FE_NACIMIENTO = Fecha_BD(txtFE_NACIMIENTO.Value)
            BE_AUTOR.TX_URL = txt_TX_URL.Value
            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_AUTOR.Value = Dame_Texto(BL_AUTOR.ADD(BE_AUTOR))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_AUTOR.EDIT(BE_AUTOR)
            End If
            pConfirmacion("wf_autor.aspx?ID_AUTOR=" & hdnID_AUTOR.Value & "&estadoPag=2", "Se grabo el Autor", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_AUTOR.Dispose()
            BL_AUTOR = Nothing
            BE_AUTOR.Dispose()
            BE_AUTOR = Nothing
        End Try
    End Sub
End Class
