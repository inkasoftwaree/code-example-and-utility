Option Explicit On 
Option Strict On
Imports System.Text
Imports JNE.UTILITARIO.Funciones
Public Class WORKBOOK
    Private ESTILOS_() As STYLE = New STYLE() {}
    Private AUTOR_ As String
    Private COMPANIA_ As String
    Private NOMBRE_HOJA_ As String
    Private TITULO_ As String
    Public HORIENTACION_HOJA_ As E_ORIENTACION
    Private sb As StringBuilder = Nothing
    Private NO_ORIENTACION_HOJA_ As E_ORIENTACION
    Private CONSTANTE_ As CONSTANTE
    Private ESCALA_ As Integer
    Private CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR_ As Integer
    Private FILAS_BLOQUEADAS_ As Integer
    Public Property FILAS_BLOQUEADAS() As Integer
        Get
            Return FILAS_BLOQUEADAS_
        End Get
        Set(ByVal Value As Integer)
            FILAS_BLOQUEADAS_ = Value
        End Set
    End Property

    Public Property CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR() As Integer
        Get
            Return CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR_
        End Get
        Set(ByVal Value As Integer)
            CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR_ = Value
        End Set
    End Property
    Public Property ESCALA() As Integer
        Get
            Return ESCALA_
        End Get
        Set(ByVal Value As Integer)
            ESCALA_ = Value
        End Set
    End Property
    Public Property TITULO() As String
        Get
            Return TITULO_
        End Get
        Set(ByVal Value As String)
            TITULO_ = Value
        End Set
    End Property
    Public Property AUTOR() As String
        Get
            Return AUTOR_
        End Get
        Set(ByVal Value As String)
            AUTOR_ = Value
        End Set
    End Property
    Public Property COMPANIA() As String
        Get
            Return COMPANIA_
        End Get
        Set(ByVal Value As String)
            COMPANIA_ = Value
        End Set
    End Property
    Public Property NOMBRE_HOJA() As String
        Get
            Return NOMBRE_HOJA_
        End Get
        Set(ByVal Value As String)
            NOMBRE_HOJA_ = Value
        End Set
    End Property
    Public Function ANADIR_ESTILOS(ByVal STYLE__ As STYLE) As STYLE
        Try
            ReDim Preserve ESTILOS_(ESTILOS_.Length)
            ESTILOS_(ESTILOS_.Length - 1) = STYLE__
            Return ESTILOS_(ESTILOS_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'Public Sub ANADIR_ESTILOS(ByVal STYLE__ As STYLE)
    '    Try
    '        ReDim Preserve ESTILOS_(ESTILOS_.Length)
    '        ESTILOS_(ESTILOS_.Length - 1) = STYLE__
    '        Return ESTILOS_(ESTILOS_.Length - 1)
    '    Catch ex As Exception
    '        Throw ex
    '    End Try
    'End Sub
    Public Property HORIENTACION_HOJA() As E_ORIENTACION
        Get
            Return HORIENTACION_HOJA_
        End Get
        Set(ByVal value As E_ORIENTACION)
            HORIENTACION_HOJA_ = value
        End Set
    End Property



    Public Function Mostrar(ByVal sb_contenido As StringBuilder) As String
        'Declaracion del Esquema XML
        sb.Append("<html xmlns:o=""urn:schemas-microsoft-com:office:office"" ")
        sb.Append("xmlns:x=""urn:schemas-microsoft-com:office:excel"" ")
        sb.Append("xmlns=""http://www.w3.org/TR/REC-html40\"">")
        ''Encabezado
        sb.Append("<head>")
        sb.Append("<meta http-equiv=Content-Type content=""text/html; charset=windows-1252"">")
        sb.Append("<meta name=ProgId content=Excel.Sheet>")
        sb.Append("<meta name=Generator content=""Microsoft Excel 9""><!--[if gte mso 9]>")
        sb.Append("<head>")
        sb.Append("<meta http-equiv=Content-Type content=""text/html; charset=windows-1252"">")
        sb.Append("<meta name=ProgId content=Excel.Sheet>")
        sb.Append("<meta name=Generator content=""Microsoft Excel 9""><!--[if gte mso 9]>")

        'Propiedades del Documento
        sb.Append("<!--[if gte mso 9]><xml>")
        sb.Append("<o:DocumentProperties>")
        sb.Append("<o:Subject>" & Traslado(TITULO_) & "</o:Subject>")
        sb.Append("<o:Author>" & Traslado(AUTOR_) & "</o:Author>")
        sb.Append("<o:LastAuthor>" & Traslado(AUTOR_) & "</o:LastAuthor>")
        sb.Append("<o:Created>" & Date.Now.ToString("dd/MM/yyyy HH:MM:") & " Horas </o:LastPrinted>")
        sb.Append("<o:Company>" & Traslado(COMPANIA_) & "</o:Company>")
        sb.Append("<o:Version>1.0</o:Version>")
        sb.Append("</o:DocumentProperties>")
        sb.Append("</xml><![endif]-->")
        p_Estilos_X_Defecto()

        p_Propiedades_Documento()

        sb.Append("</head>")
        sb.Append("<body link=blue vlink=purple>")
        sb.Append("<table class=tbl >")

        sb.Append(sb_contenido.ToString)

        sb.Append("</table>")
        sb.Append("</body>")
        sb.Append("</html>")

        Return sb.ToString()
    End Function

    Private AREA_IMPRESION_ As String = ""
    Public Sub PRINT_AREA(ByVal COLUMN_1 As String, ByVal ROW_1 As Integer, ByVal COLUMN_2 As String, ByVal ROW_2 As Integer)
        AREA_IMPRESION_ = "$" & COLUMN_1 & "$" & ROW_1 & ":" & "$" & COLUMN_2 & "$" & ROW_2
        'sb.Append("<x:Formula>=" & NOMBRE_HOJA_ & "!$A$2:$P$" & dt.Rows.Count + 1 & "</x:Formula>")
    End Sub

    Private Sub p_Propiedades_Documento()
        sb.Append("<xml>")
        sb.Append("<x:ExcelWorkbook>")
        sb.Append("<x:ExcelWorksheets>")
        sb.Append("<x:ExcelWorksheet>")
        sb.Append("<x:Name>" & NOMBRE_HOJA_ & "</x:Name>")
        sb.Append("<x:WorksheetOptions>")

        sb.Append("<x:DefaultColWidth>10</x:DefaultColWidth>")

        sb.Append("<x:Print>")
        sb.Append("<x:ValidPrinterInfo/>")
        sb.Append("<x:PaperSizeIndex>9</x:PaperSizeIndex>")
        sb.Append("<x:Scale>" & ESCALA_ & "</x:Scale>")
        sb.Append("<x:HorizontalResolution>600</x:HorizontalResolution>")
        sb.Append("<x:VerticalResolution>600</x:VerticalResolution>")
        sb.Append("</x:Print>")


        sb.Append("<x:Selected/>")

        sb.Append("<x:FreezePanes/>")
        sb.Append("<x:FrozenNoSplit/>")

        sb.Append("<x:SplitHorizontal>" & FILAS_BLOQUEADAS_ & "</x:SplitHorizontal>")
        sb.Append("<x:TopRowBottomPane>" & FILAS_BLOQUEADAS_ & "</x:TopRowBottomPane>")
        sb.Append("<x:ActivePane>2</x:ActivePane>")
        sb.Append("<x:Panes>")
        sb.Append("<x:Pane>")
        sb.Append("<x:Number>3</x:Number>")
        sb.Append("</x:Pane>")
        sb.Append("<x:Pane>")
        sb.Append("<x:Number>2</x:Number>")
        sb.Append("<x:ActiveRow>19</x:ActiveRow>")
        sb.Append("</x:Pane>")
        sb.Append("</x:Panes>")
        sb.Append("</x:WorksheetOptions>")
        sb.Append("</x:ExcelWorksheet>")
        sb.Append("</x:ExcelWorksheets>")
        sb.Append("<x:ProtectStructure>False</x:ProtectStructure>")
        sb.Append("<x:ProtectWindows>False</x:ProtectWindows>")
        sb.Append("</x:ExcelWorkbook>")
        sb.Append("<x:ExcelName>")
        sb.Append("<x:Name>Print_Area</x:Name>")
        sb.Append("<x:SheetIndex>1</x:SheetIndex>")

        sb.Append("<x:Formula>=" & NOMBRE_HOJA_ & "!" & AREA_IMPRESION_ & "</x:Formula>")

        sb.Append("</x:ExcelName>")
        sb.Append("<x:ExcelName>")
        sb.Append("<x:Name>Print_Titles</x:Name>")
        sb.Append("<x:SheetIndex>1</x:SheetIndex>")
        sb.Append("<x:Formula>=" & NOMBRE_HOJA_ & "!$1:$" & CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR_ & "</x:Formula>")
        sb.Append("</x:ExcelName>")

        sb.Append("</xml>")
        ' sb.Append("<![endif]-->")


    End Sub
    Private Sub p_Estilos_X_Defecto()
        sb.Append("<style>")

        sb.Append("@page")
        sb.Append("{mso-header-data:""&C&\0022Arial\,Negrita\0022&12Reporte de Autoridades Vigentes al " & Date.Now.ToString("dd/MM/yyyy HH:MM") & " Horas"";")
        sb.Append("{mso-footer-data:""&CPagina &P de &\#"";")
        sb.Append("margin:.51in .39in .39in .39in;")
        sb.Append("mso-header-margin:0in;")
        sb.Append("mso-footer-margin:0in;")

        sb.Append("mso-displayed-decimal-separator:""\."";")
        sb.Append("mso-displayed-thousand-separator:""\,"";")

        sb.Append("mso-page-orientation:" & CONSTANTE_.Orientacion_Hoja(HORIENTACION_HOJA_) & ";")
        sb.Append("}")

        'sb.Append("tr")
        'sb.Append("{mso-height-source:auto;}")

        'sb.Append("col")
        'sb.Append("{mso-width-source:auto;}")

        'sb.Append("br")
        'sb.Append("{mso-data-placement:same-cell;}")

        sb.Append(".cssgeneral")
        sb.Append("{mso-number-format:General;")
        sb.Append("text-align:general;")
        sb.Append("vertical-align:top;")
        sb.Append("white-space:nowrap;")
        sb.Append("mso-background-source:auto;")
        sb.Append("mso-pattern:auto;")
        sb.Append("color:windowtext;")
        sb.Append("font-size:10.0pt;")
        sb.Append("font-style:normal;")
        sb.Append("text-decoration:none;")
        sb.Append("font-family:Arial, sans-serif;")
        sb.Append("mso-generic-font-family:Arial;")
        sb.Append("mso-font-charset:0;")
        sb.Append("border:none;")
        sb.Append("mso-protection:locked visible;")
        sb.Append("mso-style-name:Normal;")
        sb.Append("mso-style-id:0;}")

        'sb.Append("td")
        'sb.Append("{mso-style-parent:cssgeneral;")
        'sb.Append("padding:1px;")
        'sb.Append("mso-ignore:padding;")
        'sb.Append("color:windowtext;")
        'sb.Append("font-size:10.0pt;")
        'sb.Append("font-style:normal;")
        'sb.Append("text-decoration:none;")
        'sb.Append("border:.5pt hairline black;")
        'sb.Append("mso-background-source:auto;")
        'sb.Append("mso-pattern:auto;")
        'sb.Append("mso-protection:locked visible;")
        ''sb.Append("white-space:nowrap;")
        'sb.Append("mso-spacerun: yes;")
        'sb.Append("}")

        Dim s As STYLE
        For Each s In ESTILOS_
            sb.Append(s.A_Texto)
        Next s

        'sb.Append(".cabeza")
        'sb.Append("{mso-style-parent:cssgeneral;")
        'sb.Append("background:yellow;")
        'sb.Append("border:.5pt hairline black;")
        'sb.Append("mso-pattern:auto none;")
        'sb.Append("}")

        'sb.Append(".encabezado")
        'sb.Append("{mso-style-parent:cssgeneral;")
        'sb.Append("background:silver;")
        'sb.Append("border:.5pt hairline black;")
        'sb.Append("mso-pattern:auto none;")
        'sb.Append("}")

        'sb.Append(".espencabezado")
        'sb.Append("{mso-style-parent:cssgeneral;")
        'sb.Append("background:white;")
        'sb.Append("border:none;")
        'sb.Append("mso-pattern:auto none;")
        'sb.Append("}")


        'sb.Append(".cssnumero")
        'sb.Append("{mso-style-parent:cssgeneral;")
        'sb.Append("background:white;")
        'sb.Append("border:none;")
        'sb.Append("mso-number-format:0;")
        'sb.Append("mso-pattern:auto none;")
        'sb.Append("}")

        sb.Append("-->")
        sb.Append("</style>")
    End Sub

    Public Sub New()
        NOMBRE_HOJA_ = "HOJA_1"
        ESCALA_ = 60
        FILAS_BLOQUEADAS_ = 1
        CONSTANTE_ = New CONSTANTE
        HORIENTACION_HOJA_ = E_ORIENTACION.Horizontal
        sb = New StringBuilder("")
    End Sub
    Protected Overloads Sub Dispose(ByVal disposing As Boolean)
        ESTILOS_ = Nothing
        AUTOR_ = Nothing
        COMPANIA_ = Nothing
        NOMBRE_HOJA_ = Nothing
        TITULO_ = Nothing
        HORIENTACION_HOJA_ = Nothing
        sb = Nothing
        NO_ORIENTACION_HOJA_ = Nothing
        CONSTANTE_.Dispose()
        CONSTANTE_ = Nothing
        MyBase.Finalize()
    End Sub
End Class
