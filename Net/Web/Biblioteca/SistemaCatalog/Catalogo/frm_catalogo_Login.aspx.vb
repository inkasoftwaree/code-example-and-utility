Option Strict On
Option Explicit On
'Imports System.Web.Security
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
Partial Class frm_catalogo_Login
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            hdn_id_material.Value = Request("id_material")
            hdn_id_analitico.Value = Request("id_analitico")
            hdn_id_tipo_material.Value = Request("id_tipo_material")
            hdn_id_adquisicion.Value = Request("id_adquisicion")
            hdn_id_ubicacion.Value = Request("id_ubicacion")
        Else
            If hdn_bandera.Value.Trim.ToUpper = "ACEPTA" Then
                hdn_bandera.Value = ""
                p_Ingresar()
            End If
        End If
    End Sub

    Private Sub p_Ingresar()
        Dim WSActiveDirectory As New WSAD.ActiveDirectory
        Dim encSOAP As New WSAD.Encabezado
        encSOAP.usuario = "p0Fd9M71M78="
        encSOAP.clave = "c7lANyp+u9xT1GNp7QHhfQ=="
        WSActiveDirectory.EncabezadoValue = encSOAP
        Dim BL_CLIENTE As New BL.BL_CLIENTE
        Dim BE_CLIENTE As New BE.BE_CLIENTE
        Dim BL_PRESTAMO As New BL.BL_PRESTAMO
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO As New BE.BE_PRESTAMO
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Try
            If Not Dame_Texto(txt_usuario.Value) Is Nothing And Not Dame_Texto(txt_clave.Value) Is Nothing Then
                Dim by_resultado As Byte = WSActiveDirectory.Login(txt_usuario.Value, txt_clave.Value.ToString)
                If by_resultado = 1 Then
                    BE_CLIENTE.TX_USUARIO = Dame_Texto(txt_usuario.Value)
                    BE_CLIENTE = BL_CLIENTE.LST_X_USUARIO(BE_CLIENTE)
                    If BE_CLIENTE.FL_ENCONTRADO = True Then

                        BE_ADQUISICION.ID_MATERIAL = Dame_Entero(hdn_id_material.Value)
                        Dim ADQUISICION_COL As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.lst(BE_ADQUISICION)
                        If ADQUISICION_COL.Count > 0 Then
                            BE_ADQUISICION.ID_ADQUISICION = ADQUISICION_COL.Item(0).ID_ADQUISICION
                        Else
                            Response.Write("<script>alert('No hay disponibilidad del Material, Consulte en la Biblioteca');</script>")
                            Exit Sub
                        End If

                        BE_PRESTAMO.ID_CLIENTE = BE_CLIENTE.ID_CLIENTE
                        BE_PRESTAMO.ID_TIPO_PRESTAMO = 2
                        BE_PRESTAMO.FE_RESERVA = Date.Now.ToString("yyyyMMdd")


                        BE_PRESTAMO_DETALLE.ID_MATERIAL = ADQUISICION_COL.Item(0).ID_MATERIAL
                        BE_PRESTAMO_DETALLE.ID_TIPO_MATERIAL = ADQUISICION_COL.Item(0).ID_TIPO_MATERIAL
                        BE_PRESTAMO_DETALLE.ID_ADQUISICION = ADQUISICION_COL.Item(0).ID_ADQUISICION
                        BE_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO = ADQUISICION_COL.Item(0).ID_ADQUISICION
                        BE_PRESTAMO.COL_PRESTAMO_DETALLE.Add(BE_PRESTAMO_DETALLE)

                        BL_PRESTAMO.Agregar(BE_PRESTAMO)

                        Response.Redirect("frm_catalogo_mensaje_reserva.aspx")

                    Else
                        Response.Write("<script>alert('Usuario no autorizado');</script>")
                    End If
                ElseIf by_resultado = 2 Then
                    Response.Write("<script>alert('Usuario No Existe');</script>")
                ElseIf by_resultado = 3 Then
                    Response.Write("<script>alert('Usuario Inactivo');</script>")
                ElseIf by_resultado = 4 Then
                    Response.Write("<script>alert('Usuario Bloqueado');</script>")
                ElseIf by_resultado = 5 Then
                    Response.Write("<script>alert('Usuario con Cuenta Expirada');</script>")
                ElseIf by_resultado = 6 Then
                    Response.Write("<script>alert('Clave Incorrecta');</script>")
                ElseIf by_resultado = 7 Then
                    Response.Write("<script>alert('Error desconocido');</script>")
                End If
            Else
                Response.Write("<script>alert('Ingrese Usuario o Clave');</script>")
            End If
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            WSActiveDirectory = Nothing
            encSOAP = Nothing
            BL_CLIENTE.Dispose()
            BL_CLIENTE = Nothing
            BE_CLIENTE.Dispose()
            BE_CLIENTE = Nothing
            BL_PRESTAMO.Dispose()
            BL_PRESTAMO = Nothing
            BE_PRESTAMO.Dispose()
            BE_PRESTAMO = Nothing
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Sub

End Class