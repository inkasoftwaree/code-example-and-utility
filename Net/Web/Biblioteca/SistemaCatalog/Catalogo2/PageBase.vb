Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Text
Imports JNE.UTILITARIO
Imports JNE.UTILITARIO.Funciones
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization
Imports System.Reflection
Public Enum Estado_Actualizacion
    Sin_Definir = 0
    Grabar = 1
    Editar = 2
    Preliminar = 3
    Adquisicion = 4
End Enum

Public Class PageBase
    Inherits System.Web.UI.Page

    Protected Sub EstadoPag(ByVal estadopag As Object)
        Session("EstadoActualizacion") = estadopag
    End Sub

    ReadOnly Property Estado() As Estado_Actualizacion
        Get
            If esNulo(Session("EstadoActualizacion")) Then
                Return Estado_Actualizacion.Sin_Definir
            ElseIf Session("EstadoActualizacion").ToString = "1" Then
                Return Estado_Actualizacion.Grabar
            ElseIf Session("EstadoActualizacion").ToString = "2" Then
                Return Estado_Actualizacion.Editar
            ElseIf Session("EstadoActualizacion").ToString = "3" Then
                Return Estado_Actualizacion.Preliminar
            ElseIf Session("EstadoActualizacion").ToString = "4" Then
                Return Estado_Actualizacion.Adquisicion
            Else
                Return Estado_Actualizacion.Sin_Definir
            End If
        End Get
    End Property


    Private Sub Page_Init(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Init
        Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Response.Cache.SetExpires(Date.Now.AddDays(-1))
    End Sub

    Protected Sub ShowErrorMessage(ByVal ex As Exception, Optional ByVal FL_MOSTRAR_ERROR As Boolean = False)
        Dim BL_ERROR As New BL.BL_ERROR
        Dim BE_ERROR As New BE.BE_ERROR
        Try
            Dim st As New StackTrace(ex, True)
            Dim sbUBICACION As New System.Text.StringBuilder("")
            Dim sbDESCRIPCION As New System.Text.StringBuilder("")
            For i As Integer = 0 To st.FrameCount - 1
                Dim sf As StackFrame = st.GetFrame(i)
                Dim mi As MemberInfo = sf.GetMethod
                sbUBICACION.Append("CAPA N° " & i + 1 & ": ")
                sbUBICACION.Append(mi.DeclaringType.Namespace & "." & mi.DeclaringType.Name & "." & mi.Name & "; ")
            Next
            BE_ERROR.TX_UBICACION = sbUBICACION.ToString
            For Each data As DictionaryEntry In ex.Data
                If Dame_Texto(data.Key) = "TIPO_ERROR" Then
                    BE_ERROR.TX_TIPO_ERROR = Dame_Texto(data.Value)
                End If
                If Dame_Texto(data.Key) = "BD_CONSULTA_ORIGEN" Then
                    BE_ERROR.TX_DESCRIPCION_ERROR = Dame_Texto(data.Value)
                End If
            Next
            If Dame_Texto(BE_ERROR.TX_TIPO_ERROR) Is Nothing Then
                BE_ERROR.TX_TIPO_ERROR = "EN CODIGO DE PRESENTACION O NEGOCIO"
                BE_ERROR.TX_DESCRIPCION_ERROR = ex.Message
            End If

            BL_ERROR.Agregar(BE_ERROR)

            Dim o_mail As New JNE.UTILITARIO.Correo_WEB_DAV
            Dim SB_ERROR As New System.Text.StringBuilder("<style type='text/css'>")
            SB_ERROR.Append(".tbl{font-family: sans-serif,Arial,Helvica;text-align: left;border-collapse: collapse;border: 1px;width: 100%;}")
            SB_ERROR.Append(".tbl caption{font: bold 12pt sans-serif,Arial,Helvica;color: #FFFFFF;text-align: center;background-color: #ffffff;padding: 2px;}")
            SB_ERROR.Append(".tbl thead th{font: normal 11pt sans-serif,Arial,Helvica;color: #ffffff;text-align: center;background-color: #808080;border: 1px solid #d3e3f3;}")
            SB_ERROR.Append(".tbl tbody td{font: normal 10pt sans-serif,Arial,Helvica;color: #000000;text-align: left;background-color: #FFFFFF;border: 1px solid #d3e3f3;}")
            SB_ERROR.Append(".tbl tbody th{font: normal 10pt sans-serif,Arial,Helvica;color: #4386c7;text-align: left;padding: 3px;background-color: #E4F0FC;border: 1px solid #d3e3f3;}")
            SB_ERROR.Append(".tbl tfoot td{font: normal 10pt sans-serif,Arial,Helvica;background-color: #ffffff;padding: 5px;border: 0px;text-align: center;}")
            SB_ERROR.Append("</style>")

            SB_ERROR.Append("<table class=tbl >")
            SB_ERROR.Append("<tr>")
            SB_ERROR.Append("<th>" & Traslado("TIPO ERROR") & "</th>")
            SB_ERROR.Append("<td>" & Traslado(BE_ERROR.TX_TIPO_ERROR) & "</td>")
            SB_ERROR.Append("</tr>")
            SB_ERROR.Append("<tr>")
            SB_ERROR.Append("<th>" & Traslado("UBICACION") & "</th>")
            SB_ERROR.Append("<td>" & Traslado(BE_ERROR.TX_UBICACION) & "</td>")
            SB_ERROR.Append("</tr>")
            SB_ERROR.Append("<tr>")
            SB_ERROR.Append("<th>" & Traslado("DESCRIPCION") & "</th>")
            SB_ERROR.Append("<td>" & Traslado(BE_ERROR.TX_DESCRIPCION_ERROR) & "</td>")
            SB_ERROR.Append("</tr>")
            SB_ERROR.Append("<tr>")
            SB_ERROR.Append("<th>" & Traslado("USUARIO") & "</th>")
            SB_ERROR.Append("<td>" & Traslado(BE_ERROR.TX_USU_CRE) & "</td>")
            SB_ERROR.Append("</tr>")
            SB_ERROR.Append("</table>")

            o_mail.TX_ASUNTO = "CEDIE-ERROR"
            o_mail.TX_CONTENIDO = SB_ERROR.ToString
            o_mail.Enviar(True)

            If FL_MOSTRAR_ERROR = True Then
                Err(SB_ERROR.ToString)
            Else
                Err("Se ha producido un error por favor comuniquese con Informatica")
            End If

        Catch e As Exception
            Dim TX As String = "fin"
        Finally
            BL_ERROR.Dispose()
            BL_ERROR = Nothing
            BE_ERROR.Dispose()
            BE_ERROR = Nothing
        End Try
    End Sub

    'Public Function lst_lnk(ByVal tx_opcion As String) As String
    '    Return rx_men.lst.GetString(tx_opcion).ToString
    'End Function
    Public Function getTipo(ByVal ID_GRUPO As Integer, Optional ByVal FL_MOSTRAR_MENSAJE As Boolean = True) As List(Of BE.BE_TIPO)
        Dim BL_TIPO As New BL.BL_TIPO
        Dim BE_TIPO As New BE.BE_TIPO
        Try
            BE_TIPO.ID_GRUPO = ID_GRUPO
            Dim LST_TIPO As List(Of BE.BE_TIPO) = BL_TIPO.LST_ACTIVOS(BE_TIPO)
            If FL_MOSTRAR_MENSAJE = True Then
                Dim _ITEM_SELECT As New BE.BE_TIPO
                _ITEM_SELECT.ID_TIPO = 0
                _ITEM_SELECT.TX_TIPO = "<Seleccionar>"
                LST_TIPO.Sort(New Sorter(Of BE.BE_TIPO)("TX_TIPO ASC"))
                LST_TIPO.Insert(0, _ITEM_SELECT)
            End If
            Return LST_TIPO
        Catch ex As Exception
            ShowErrorMessage(ex)
            Return Nothing
        Finally
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
        End Try
    End Function

    Public Function getTipoMaterial(Optional ByVal CBO As Object = Nothing) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As List(Of BE.BE_TIPO) = getTipo(1)
        If Not CBO Is Nothing Then
            pCargaCombo(Of BE.BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO")
        End If
        Return _RESULTADO
    End Function
    Public Function getIdioma(Optional ByVal CBO As Object = Nothing) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As List(Of BE.BE_TIPO) = getTipo(2)
        If Not CBO Is Nothing Then
            pCargaCombo(Of BE.BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO")
        End If
        Return _RESULTADO
    End Function
    Public Function getFormaAdquisicion(Optional ByVal CBO As Object = Nothing) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As List(Of BE.BE_TIPO) = getTipo(3)
        If Not CBO Is Nothing Then
            pCargaCombo(Of BE.BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO")
        End If
        Return _RESULTADO
    End Function
    Public Function getTipoFormato(Optional ByVal CBO As Object = Nothing) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As List(Of BE.BE_TIPO) = getTipo(4)
        If Not CBO Is Nothing Then
            pCargaCombo(Of BE.BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO")
        End If
        Return _RESULTADO
    End Function
    Public Function getArea(Optional ByVal CBO As Object = Nothing) As List(Of BE.BE_TIPO)
        Dim _RESULTADO As List(Of BE.BE_TIPO) = getTipo(5)
        If Not CBO Is Nothing Then
            pCargaCombo(Of BE.BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO")
        End If
        Return _RESULTADO
    End Function
    Public Shared Sub pCargaCombo(Of T)(ByVal CBO As Object, ByVal DATA As List(Of T), ByVal CO_CAMPO As String, ByVal NO_CAMPO As String)
        If CBO.GetType.Name = "DropDownList" Then
            Dim CBO_ As New System.Web.UI.WebControls.DropDownList
            CBO_ = CType(CBO, System.Web.UI.WebControls.DropDownList)
            CBO_.DataTextField = NO_CAMPO
            CBO_.DataValueField = CO_CAMPO
            CBO_.DataSource = DATA
            CBO_.DataBind()
        ElseIf CBO.GetType.Name = "HtmlSelect" Then
            Dim CBO_ As New System.Web.UI.HtmlControls.HtmlSelect
            CBO_ = CType(CBO, System.Web.UI.HtmlControls.HtmlSelect)
            CBO_.DataTextField = NO_CAMPO
            CBO_.DataValueField = CO_CAMPO
            CBO_.DataSource = DATA
            CBO_.DataBind()
        End If
    End Sub

    Public Sub pConfirmacion(ByVal TX_URL As String, ByVal TX_MENSAJE As String, Optional ByVal TX_COMANDO_REFRESCA As String = "", Optional ByVal FL_OCULTAR_FORM As Boolean = False) ', ByVal ParamArray prm_() As prm)
        Dim sb As New System.Text.StringBuilder
        sb.Append("<script language=JavaScript>")
        sb.Append("pConfirmacion('" & TX_URL & "','" & TX_MENSAJE & "','" & TX_COMANDO_REFRESCA & "'," & FL_OCULTAR_FORM.ToString.ToLower & ");")
        sb.Append("</script>")
        Dim js As String = sb.ToString()
        If Not ClientScript.IsClientScriptBlockRegistered("pConfirmacion") Then
            ClientScript.RegisterClientScriptBlock(Form.GetType, "pConfirmacion", js)
        End If
        If FL_OCULTAR_FORM = False Then
            Session("txMENSAJECONFIRMACION") = TX_MENSAJE
        End If
    End Sub

    Public Function fHtmlItemAutocomplete(Of T)(ByVal obj As Object, ByVal TX_CAMPO_CODIGO As String, ByVal TX_CAMPO_TEXTO As String, Optional ByVal FL_BLOQUEADO As Boolean = False) As String
        If obj Is Nothing Then
            obj = " "
        End If
        Dim TIPO As Type = obj.GetType
        Dim sb As New System.Text.StringBuilder("")
        If TIPO.Namespace = "System.Collections.Generic" Then
            For Each _ITEM As T In CType(obj, List(Of T))
                Dim _ITEM_TYPE As Type = _ITEM.GetType
                Dim CAMPO_CODIGO As PropertyInfo = _ITEM_TYPE.GetProperty(TX_CAMPO_CODIGO)
                Dim CAMPO_TEXTO As PropertyInfo = _ITEM_TYPE.GetProperty(TX_CAMPO_TEXTO)
                sb.Append("<li id=" & CAMPO_CODIGO.GetValue(_ITEM, Nothing).ToString & " class=tagit-choice>" & CAMPO_TEXTO.GetValue(_ITEM, Nothing).ToString & "<a onclick=pRemoveItem(this); class=tagit-close>x</a></li>")
            Next
        Else
            sb.Append("<li id=" & TX_CAMPO_CODIGO & " class=tagit-choice>" & TX_CAMPO_TEXTO & If(FL_BLOQUEADO = False, "<a onclick=pRemoveItem(this); class=tagit-close>x</a>", "") & "</li>")
        End If
        Return sb.ToString
    End Function

    Public Function fItemsAutocomplete(ByRef hdn As HtmlInputHidden) As List(Of String)
        Dim _RESULTADO As New List(Of String)
        If Dame_Texto(hdn.Value) Is Nothing Then
            hdn.Value = ""
        Else
            For Each ID As String In hdn.Value.Split(Convert.ToChar(","))
                If Not Dame_Texto(ID) Is Nothing Then
                    _RESULTADO.Add(ID)
                End If
            Next
        End If
        Return _RESULTADO
    End Function

    Public Sub Err(ByVal TX_MENSAJE As String)
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        p.InnerHtml = p.InnerHtml & "<div class='error' style='width:90%;'>" & TX_MENSAJE & "</div>"
    End Sub
    Public Sub Msg(ByVal TX_MENSAJE As String)
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        p.InnerHtml = p.InnerHtml & "<div class='ok' style='width:90%;'>" & TX_MENSAJE & "</div>"
    End Sub
    Public Function Err() As Boolean
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        If Dame_Texto(p.InnerHtml) Is Nothing Then
            Return False
        Else
            Return True
        End If
    End Function

    Private Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        If Not p Is Nothing Then
            p.InnerHtml = ""
        End If
        If Not Dame_Texto(Session("txMENSAJECONFIRMACION")) Is Nothing Then
            Msg(Dame_Texto(Session("txMENSAJECONFIRMACION")))
            Session("txMENSAJECONFIRMACION") = Nothing
        End If




    End Sub

    Public Sub pAgregarVisita(ByVal ID_PAGINA As Integer)
        Dim BL_VISITA As New BL.BL_VISITA
        Try
            BL_VISITA.ADD(ID_PAGINA)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_VISITA.Dispose()
            BL_VISITA = Nothing
        End Try
    End Sub

End Class

