Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Text
Imports UTILITARIO, UTILITARIO.Funciones, BE.BE_BASE, BE, BL
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization
Imports System.Runtime.Serialization.Json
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
        ViewState("EstadoActualizacion") = estadopag
    End Sub
    ReadOnly Property Estado() As Estado_Actualizacion
        Get
            If Dame_Texto(ViewState("EstadoActualizacion")) Is Nothing Then
                Return Estado_Actualizacion.Sin_Definir
            ElseIf Dame_Texto(ViewState("EstadoActualizacion")) = "1" Then
                Return Estado_Actualizacion.Grabar
            ElseIf Dame_Texto(ViewState("EstadoActualizacion")) = "2" Then
                Return Estado_Actualizacion.Editar
            ElseIf Dame_Texto(ViewState("EstadoActualizacion")) = "3" Then
                Return Estado_Actualizacion.Preliminar
            ElseIf Dame_Texto(ViewState("EstadoActualizacion")) = "4" Then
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
        Dim NU_POS_INI As Integer = ex.Message.IndexOf("|")
        If NU_POS_INI > -1 Then
            Dim TX_ As String = ex.Message.Substring(NU_POS_INI + 1)
            Dim NU_POS_FIN As Integer = TX_.IndexOf("|")
            Err(TX_.Substring(0, NU_POS_FIN))
            Exit Sub
        End If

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

            If FL_MOSTRAR_ERROR = True Then
                Err(BE_ERROR.TX_DESCRIPCION_ERROR)
            Else
                If Dame_Texto(ex.Message).Contains("|") Then
                    Err(Dame_Texto(ex.Message).Replace("|", ""), False)
                Else
                    Err("Error, por favor comuniquese con su Administrador", True)
                End If

            End If

            BL_ERROR.Agregar(BE_ERROR)

        Catch e As Exception
            Dim TX As String = "fin"
        Finally
            BL_ERROR.Dispose()
            BL_ERROR = Nothing
            BE_ERROR.Dispose()
            BE_ERROR = Nothing
        End Try
    End Sub

    Public Function lst_lnk(ByVal tx_opcion As String) As String
        Return rx_men.lst.GetString(tx_opcion).ToString
    End Function
    Public Function getTipo(ByVal ID_GRUPO As Integer) As List(Of BE.BE_TIPO)
        Dim BL_TIPO As New BL.BL_TIPO
        Dim BE_TIPO As New BE.BE_TIPO
        Try
            BE_TIPO.ID_GRUPO = ID_GRUPO
            Dim LST_TIPO As List(Of BE.BE_TIPO) = BL_TIPO.LST_ACTIVOS(BE_TIPO)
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

    Public Function getTipoMaterial(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(1)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function

    Public Function getIdioma(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(2)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function
    Public Function getTipoDocumento(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(12)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function
    Public Function getFormaAdquisicion(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(3)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function
    Public Function getTipoPeriodicidad(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(4)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function
    Public Function getSeccion(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(8)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function
    Public Function getTipoArchivo(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(13)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function

    Public Function getArea(Optional ByVal CBO As HtmlSelect = Nothing) As List(Of BE_TIPO)
        Dim _RESULTADO As List(Of BE_TIPO) = getTipo(5)
        If Not CBO Is Nothing Then
            fHtmlSelect(Of BE_TIPO)(CBO, _RESULTADO, "ID_TIPO", "TX_TIPO", True, True, "FL_DEFAULT")
        End If
        Return _RESULTADO
    End Function
    Public Shared Function fHtmlSelect(Of T)(ByVal CBO As System.Web.UI.HtmlControls.HtmlSelect, ByVal DATA As List(Of T), ByVal CO_CAMPO As String, _
                                         ByVal NO_CAMPO As String, Optional ByVal FL_ORDENAR As Boolean = False, _
                                         Optional ByVal FL_MENSAJE As Boolean = False, Optional ByVal FL_DEFAULT As String = Nothing) As System.Web.UI.HtmlControls.HtmlSelect
        If CBO Is Nothing Then Return Nothing
        If FL_ORDENAR = True Then
            DATA.Sort(New Sorter(Of T)(NO_CAMPO))
        End If

        CBO.DataTextField = NO_CAMPO
        CBO.DataValueField = CO_CAMPO
        CBO.DataSource = DATA
        CBO.DataBind()
        If FL_MENSAJE = True Then
            CBO.Items.Insert(0, New ListItem(fMenSeleccionar, "0"))
        End If
        If Not FL_DEFAULT Is Nothing And DATA.Count > 0 Then
            Dim _ITEM As T = DATA.Find(Function(c As T) (Dame_Entero(c.GetType.GetProperty(FL_DEFAULT).GetValue(c, Nothing)) = 1))
            If Not _ITEM Is Nothing Then
                Dim _ITEM_TYPE As Type = _ITEM.GetType
                Dim CAMPO_CODIGO As PropertyInfo = _ITEM_TYPE.GetProperty(CO_CAMPO)
                If Not _ITEM Is Nothing Then
                    CBO.Value = CAMPO_CODIGO.GetValue(_ITEM, Nothing).ToString
                End If
            End If
        End If
        Return CBO
    End Function

    Public Sub pConfirmacion(ByVal TX_URL As String, ByVal TX_MENSAJE As String, Optional ByVal TX_COMANDO_REFRESCA As String = "", Optional ByVal FL_OCULTAR_FORM As Boolean = False) ', ByVal ParamArray prm_() As prm)
        Dim sb As New System.Text.StringBuilder
        sb.Append("<script language=JavaScript>")
        sb.Append("pConfirmacion('" & TX_URL & "','" & TX_MENSAJE & "','" & TX_COMANDO_REFRESCA & "'," & FL_OCULTAR_FORM.ToString.ToLower & ");")
        sb.Append("</script>")
        Dim js As String = sb.ToString()
        If Not ClientScript.IsClientScriptBlockRegistered("pConfirmacion") Then
            ClientScript.RegisterClientScriptBlock(Form.GetType, "pConfirmacion", js)
        End If

        If FL_OCULTAR_FORM = False And Not Dame_Texto(TX_MENSAJE) Is Nothing Then
            Session("txMENSAJECONFIRMACION") = TX_MENSAJE
        End If
    End Sub

    Public Function fHtmlItemAutocomplete(Of T)(ByVal obj As Object, ByVal TX_CAMPO_CODIGO As String, ByVal TX_CAMPO_TEXTO As String, Optional ByVal FL_BLOQUEADO As Boolean = False, Optional ByVal TX_FUNCION As String = "") As String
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
            If Not Dame_Texto(TX_FUNCION) Is Nothing Then
                TX_FUNCION = TX_FUNCION & "();"
            End If
            sb.Append("<li id=" & TX_CAMPO_CODIGO & " class=tagit-choice>" & TX_CAMPO_TEXTO & If(FL_BLOQUEADO = False, "<a onclick=pRemoveItem(this);" & TX_FUNCION & " class=tagit-close>x</a>", "") & "</li>")
        End If
        Return sb.ToString
    End Function

    Public Structure Item
        Public CODIGO As Integer
        Public TEXTO As String
    End Structure


    Public Function fItemsAutocomplete(ByRef hdn As HtmlInputHidden, Optional ByVal FL_NOMBRE As Boolean = False) As List(Of Item)
        Dim _RESULTADO As New List(Of Item)
        If Dame_Texto(hdn.Value) Is Nothing Then
            hdn.Value = ""
        Else
            For Each ID As String In hdn.Value.Split(Convert.ToChar("|"))
                If Not Dame_Texto(ID) Is Nothing Then
                    Dim _ITEM As New Item
                    If FL_NOMBRE = False Then
                        _ITEM.CODIGO = Dame_Entero(ID)
                    Else
                        Dim IL As IList = ID.Split(Convert.ToChar(";"))
                        _ITEM.CODIGO = Dame_Entero(IL(0))
                        _ITEM.TEXTO = Dame_Texto(IL(1))
                    End If
                    _RESULTADO.Add(_ITEM)
                End If
            Next
        End If
        Return _RESULTADO
    End Function

    Public Sub Err(ByVal TX_MENSAJE As String, Optional ByVal FL_SYSTEM As Boolean = False)
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        p.InnerHtml = p.InnerHtml & "<div class='" & If(FL_SYSTEM = False, "userError", "errorSys") & "'>" & TX_MENSAJE & "</div>"
        ''p.InnerHtml = p.InnerHtml & "<div class='userError' style='width:90%;'>" & TX_MENSAJE & "</div>"
    End Sub
    Public Sub systemError(ByVal TX_MENSAJE As String)
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        p.InnerHtml = p.InnerHtml & "<div class='systemError' style='width:90%;'>" & TX_MENSAJE & "</div>"
    End Sub
    Public Sub Msg(ByVal TX_MENSAJE As String)
        Dim p As HtmlGenericControl = CType(FindControl("pError"), HtmlGenericControl)
        p.InnerHtml = p.InnerHtml & "<div class='userMsg' style='width:90%;'>" & TX_MENSAJE & "</div>"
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
End Class

