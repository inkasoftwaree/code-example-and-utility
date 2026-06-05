Option Explicit On
Option Strict On
Imports System.IO
Imports UTILITARIO.Funciones
Partial Public Class ucCargarArchivo
    Inherits System.Web.UI.UserControl
    Public Event eError(ByVal ex As Exception)
    Public Event eMensaje(ByVal TX_MENSAJE As String)
    Public Event eMensajeError(ByVal TX_MENSAJE As String)
    Public Event eCargaArchivo(ByVal BI_ARCHIVO() As Byte, ByVal TX_FORMATO_ As String, ByVal TX_NOMBRE_ARCHIVO_ As String)
    Public Event eEliminaImagen()
    Private TX_FORMATO_ As String
    Private TX_NOMBRE_ARCHIVO_ As String
    Private TX_URL_ As String
    Private FL_EXISTE_ As Boolean
    Public Property FL_EXISTE() As Boolean
        Get
            Return FL_EXISTE_
        End Get
        Set(ByVal value As Boolean)
            FL_EXISTE_ = value
        End Set
    End Property
    Public Property TX_URL() As String
        Get
            Return TX_URL_
        End Get
        Set(ByVal value As String)
            TX_URL_ = value
        End Set
    End Property
    Public Property TX_FORMATO() As String
        Get
            Return TX_FORMATO_
        End Get
        Set(ByVal value As String)
            TX_FORMATO_ = value
        End Set
    End Property
    Public Property TX_NOMBRE_ARCHIVO() As String
        Get
            Return TX_NOMBRE_ARCHIVO_
        End Get
        Set(ByVal value As String)
            TX_NOMBRE_ARCHIVO_ = value
        End Set
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            pVerArchivo()
        Else
            If hdnBANDERA.Value = "CARGARARCHIVO" Then
                hdnBANDERA.Value = ""
                pCargaArchivo()
            ElseIf hdnBANDERA.Value = "ELIMINAIMAGEN" Then
                hdnBANDERA.Value = ""
                pCargaArchivo()
                RaiseEvent eEliminaImagen()
            End If
        End If
    End Sub

    Private Sub pCargaArchivo()
        Try
            Dim TX_EXTENSION As String = filCARGA.PostedFile.FileName.ToString.Substring(filCARGA.PostedFile.FileName.ToString.Length - 4, 4)
            TX_EXTENSION = TX_EXTENSION.Replace(".", "").Trim.ToUpper
            If TX_EXTENSION = "JPG" Or TX_EXTENSION = "PDF" Then
                If Not Directory.Exists(Request.PhysicalApplicationPath & "file") Then
                    Directory.CreateDirectory(Request.PhysicalApplicationPath & "file")
                End If
                Dim TargetPath As String = Request.PhysicalApplicationPath & "file\" & Path.GetFileName(filCARGA.PostedFile.FileName)
                filCARGA.PostedFile.SaveAs(TargetPath)
                If filCARGA.Value <> "" Then
                    Dim ruta As String = filCARGA.Value
                    Dim fs As FileStream = New FileStream(TargetPath, FileMode.Open, FileAccess.Read)
                    Dim BI_CONTENIDO(Dame_Entero(fs.Length)) As Byte
                    Dim BI_CONTENIDO_FINAL() As Byte
                    BI_CONTENIDO_FINAL = BI_CONTENIDO
                    fs.Read(BI_CONTENIDO, 0, Dame_Entero(fs.Length))
                    fs.Close()
                    RaiseEvent eCargaArchivo(BI_CONTENIDO_FINAL, TX_EXTENSION, filCARGA.PostedFile.FileName)
                End If
            Else
                RaiseEvent eMensajeError("Archivo con formato incorrecto")
            End If
        Catch ex As Exception
            RaiseEvent eError(ex)
        End Try
    End Sub
    Public Sub pVerArchivo()
        If FL_EXISTE = True Then
            spaEliminar.Visible = True
            spaAdjuntar.Visible = False
        ElseIf FL_EXISTE = False Then
            spaEliminar.Visible = False
            spaAdjuntar.Visible = True
            imgCARATULA.Src = "../hdlCaratula.ashx?ID_MATERIAL=0"
            imgCARATULA.Visible = True
            Exit Sub
        End If

        If Not Dame_Texto(TX_FORMATO) Is Nothing Then
            TX_FORMATO = TX_FORMATO.Replace(".", "").Trim.ToUpper
            spaTIPO_ARCHIVO.Attributes.Remove("class")
            If TX_FORMATO = "JPG" Then
                spaTIPO_ARCHIVO.Attributes.Add("class", "jpg")
                imgCARATULA.Visible = True
                superbox.HRef = "../" & TX_URL
                imgCARATULA.Src = "../" & TX_URL
            ElseIf TX_FORMATO = "PDF" Then
                imgCARATULA.Src = "../hdlCaratula.ashx?ID_MATERIAL=0"
                imgCARATULA.Visible = True
                spaTIPO_ARCHIVO.Attributes.Add("class", "pdf")
                superbox.Attributes.Remove("rel")
                superbox.HRef = "../" & TX_URL
                superbox.Target = "_blank"
            End If
            spaTIPO_ARCHIVO.Attributes.Add("title", TX_NOMBRE_ARCHIVO)
        End If
      
        'If Not Dame_Texto(TX_FUNCION_VER) Is Nothing Then
        '    btnVerArchivo.Attributes.Add("title", TX_NOMBRE_ARCHIVO)
        '    btnVerArchivo.Attributes.Add("onclick", TX_FUNCION_VER)
        'Else
        '    btnVerArchivo.Visible = False
        'End If
        'If Not Dame_Texto(TX_FUNCION_ELIMINAR) Is Nothing Then
        '    btnEliminarArchivo.Attributes.Add("onclick", TX_FUNCION_ELIMINAR)
        'End If


    End Sub

End Class