Option Strict On
Option Explicit On 
Imports System.Web.UI.WebControls, System.IO
Imports UTILITARIO.Funciones, BE, BL
Partial Class wf_CargarArchivo
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            getTipoArchivo(cboTIPO_ARCHIVO)
        Else
            If hdnBANDERA.Value = "GRABAARCHIVO" Then
                hdnBANDERA.Value = ""
                pGrabarArchivo()
            End If
        End If
    End Sub

    Private Sub pGrabarArchivo()
        If Dame_Entero(cboTIPO_ARCHIVO.Value).Equals(0) Then Err("Seleccionar Tipo de Archivo")
        If Dame_Texto(filCARGA.PostedFile.FileName) Is Nothing Then Err("Seleccionar Archivo")
        If Err() Then Exit Sub
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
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
                    BE_CARATULA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
                    BE_CARATULA.ID_TIPO_ARCHIVO = Dame_Entero(cboTIPO_ARCHIVO.Value)
                    BE_CARATULA.BL_ARCHIVO = BI_CONTENIDO_FINAL
                    BE_CARATULA.TX_FORMATO = TX_EXTENSION
                    BE_CARATULA.TX_NOMBRE_ARCHIVO = Path.GetFileNameWithoutExtension(filCARGA.PostedFile.FileName)
                    BL_CARATULA.ADD(BE_CARATULA)
                    pConfirmacion("", "Se grabo el Archivo", "CARGARARCHIVO", True)
                    'RaiseEvent eCargaArchivo(BI_CONTENIDO_FINAL, TX_EXTENSION, filCARGA.PostedFile.FileName)
                End If
            Else
                Err("Archivo con formato incorrecto")
            End If
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CARATULA = Nothing
            BE_CARATULA = Nothing
        End Try

    End Sub


End Class

