Option Strict On
Option Explicit On 
Imports System
Imports System.IO
Imports System.Text
Public Class DOCUMENT
    Inherits BASE
    Dim sb As StringBuilder = New StringBuilder
    Private NO_TITULO_ As String

    Private ENCABEZADO_ As PARAGRAPH
    Private PIE_PAGINA_ As PARAGRAPH
    Private PAGE_NUMBER_ As PAGE_NUMBER
    Private NO_AUTOR_ As String
    Private NO_COMPANIA_ As String
    Private NO_ORIENTACION_HOJA_ As E_ORIENTACION
    Private NO_TAMANO_HOJA_ As E_TAMANO_HOJA
    Private QT_ESCALA_DE_IMPRESION_ As Integer
    Private QT_ALTO_HOJA_ As Double
    Private QT_ANCHO_HOJA_ As Double
    Private QT_ALTO_ENCABEZADO_ As Double
    Private QT_ALTO_PIE_PAGINA_ As Double
    Private QT_MARGEN_SUPERIOR_ML_ As Integer
    Private QT_MARGEN_INFERIOR_ML_ As Integer
    Private QT_MARGEN_IZQUIERDO_ML_ As Integer
    Private QT_MARGEN_DERECHO_ML_ As Integer
    Private sb_contenido As New StringBuilder
    'Private NU_TAMANO_LETRA_ As Double
    Private FL_DOS_PAGINA_ As Boolean

    Private Constante_ As CONSTANTE

    Private FONT_ As FONT

    Public WriteOnly Property QT_ALTO_ENCABEZADO() As Integer
        Set(ByVal Value As Integer)
            QT_ALTO_ENCABEZADO_ = Value
        End Set
    End Property
    Public WriteOnly Property QT_ALTO_PIE_PAGINA() As Integer
        Set(ByVal Value As Integer)
            QT_ALTO_PIE_PAGINA_ = Value
        End Set
    End Property
    Public WriteOnly Property TWO_PAGES_SHEET() As Boolean
        Set(ByVal Value As Boolean)
            FL_DOS_PAGINA_ = Value
            p_Reiniciar_Tamano_Hoja()
        End Set
    End Property
    'Public WriteOnly Property NU_TAMANO_LETRA() As Double
    '    Set(ByVal Value As Double)
    '        NU_TAMANO_LETRA_ = Value
    '    End Set
    'End Property
    Public Sub ADD_PAGE_NUMBER(ByVal PAGE_NUMBER__ As PAGE_NUMBER)
        PAGE_NUMBER_ = PAGE_NUMBER__
    End Sub

    Public Sub ADD_HEAD(ByVal ENCABEZADO__ As PARAGRAPH)
        ENCABEZADO_ = ENCABEZADO__
    End Sub

    Public Sub ADD_FOOT(ByVal PIE_PAGINA__ As PARAGRAPH)
        PIE_PAGINA_ = PIE_PAGINA__
    End Sub

    Public Overridable Sub ADD_TABLE(ByVal TABLA_ As TABLE)
        sb_contenido.Append(TABLA_.A_Texto)
    End Sub
    Public Overridable Sub ADD_TABLE(ByVal TABLA_() As TABLE)
        Dim t As TABLE
        For Each t In TABLA_
            sb_contenido.Append(t.A_Texto)
        Next t
    End Sub

    Public Sub ADD_PARAGRAPH(ByVal p__() As PARAGRAPH)
        Dim p As PARAGRAPH
        For Each p In p__
            sb_contenido.Append(p.A_Texto)
        Next p
    End Sub

    Public Sub ADD_PARAGRAPH(ByVal p__ As PARAGRAPH)
        sb_contenido.Append(p__.A_Texto)
    End Sub

    Public Sub PAGE_BREAK()
        sb_contenido.Append("<w:p><w:r><w:br w:type='page'/></w:r></w:p>")
    End Sub

    Public Sub LINE_FEED(Optional ByVal QT_SALTOS__ As Integer = 1)
        Dim I As Integer = 0
        For I = 0 To QT_SALTOS__ - 1
            sb_contenido.Append("<w:p></w:p>") '"<w:p><w:r><w:cr /></w:r></w:p>") 
        Next
    End Sub
    Private Sub p_Reiniciar_Tamano_Hoja()
        If NO_TAMANO_HOJA_ = E_TAMANO_HOJA.A4 Then

            If Me.NO_ORIENTACION_HOJA_ = E_ORIENTACION.Vertical Then

                QT_ANCHO_HOJA_ = Constante_.QT_MILIMETRO * 210
                QT_ALTO_HOJA_ = Constante_.QT_MILIMETRO * 297
                If FL_DOS_PAGINA_ = True Then
                    QT_ALTO_HOJA_ = QT_ALTO_HOJA_ / 2
                End If

            ElseIf Me.NO_ORIENTACION_HOJA_ = E_ORIENTACION.Horizontal Then

                QT_ANCHO_HOJA_ = Constante_.QT_MILIMETRO * 297
                QT_ALTO_HOJA_ = Constante_.QT_MILIMETRO * 210

                If FL_DOS_PAGINA_ = True Then
                    QT_ALTO_HOJA_ = QT_ALTO_HOJA_ / 2
                End If

                If QT_MARGEN_SUPERIOR_ML_ = 25 Then QT_MARGEN_SUPERIOR_ML_ = 30
                If QT_MARGEN_INFERIOR_ML_ = 25 Then QT_MARGEN_INFERIOR_ML_ = 30
                If QT_MARGEN_IZQUIERDO_ML_ = 30 Then QT_MARGEN_IZQUIERDO_ML_ = 25
                If QT_MARGEN_DERECHO_ML_ = 30 Then QT_MARGEN_DERECHO_ML_ = 25

            End If
        End If
    End Sub


    Public WriteOnly Property NO_TAMANO_HOJA() As E_TAMANO_HOJA
        Set(ByVal Value As E_TAMANO_HOJA)
            NO_TAMANO_HOJA_ = Value
            p_Reiniciar_Tamano_Hoja()
        End Set
    End Property


    Public WriteOnly Property QT_MARGEN_DERECHO_ML() As Integer
        Set(ByVal value As Integer)
            QT_MARGEN_DERECHO_ML_ = value
        End Set
    End Property

    Public WriteOnly Property QT_MARGEN_IZQUIERDO_ML() As Integer
        Set(ByVal value As Integer)
            QT_MARGEN_IZQUIERDO_ML_ = value
        End Set
    End Property

    Public WriteOnly Property QT_MARGEN_INFERIOR_ML() As Integer
        Set(ByVal value As Integer)
            QT_MARGEN_INFERIOR_ML_ = value
        End Set
    End Property

    Public WriteOnly Property QT_MARGEN_SUPERIOR_ML() As Integer
        Set(ByVal value As Integer)
            QT_MARGEN_SUPERIOR_ML_ = value
        End Set
    End Property

    Public Property QT_ESCALA_DE_IMPRESION() As Integer
        Get
            Return QT_ESCALA_DE_IMPRESION_
        End Get
        Set(ByVal value As Integer)
            QT_ESCALA_DE_IMPRESION_ = value
        End Set
    End Property

    Public WriteOnly Property NO_HORIENTACION_HOJA() As E_ORIENTACION
        Set(ByVal value As E_ORIENTACION)
            NO_ORIENTACION_HOJA_ = value
            p_Reiniciar_Tamano_Hoja()
        End Set
    End Property

    Public Property NO_TITULO() As String
        Get
            Return NO_TITULO_
        End Get
        Set(ByVal value As String)
            NO_TITULO_ = value
        End Set
    End Property

    Public Property NO_AUTOR() As String
        Get
            Return NO_AUTOR_
        End Get
        Set(ByVal value As String)
            NO_AUTOR_ = value
        End Set
    End Property

    Public Property NO_COMPANIA() As String
        Get
            Return NO_COMPANIA_
        End Get
        Set(ByVal value As String)
            NO_COMPANIA_ = value
        End Set
    End Property

    Private Sub p_Carga()

        'Propiedades del Documento
        sb.Append("<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<?mso-application progid='Word.Document'?>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:wordDocument xmlns:w='http://schemas.microsoft.com/office/word/2003/wordml' xmlns:v='urn:schemas-microsoft-com:vml' xmlns:w10='urn:schemas-microsoft-com:office:word' xmlns:sl='http://schemas.microsoft.com/schemaLibrary/2003/core' xmlns:aml='http://schemas.microsoft.com/aml/2001/core' xmlns:wx='http://schemas.microsoft.com/office/word/2003/auxHint' xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:dt='uuid:C2F41010-65B3-11d1-A29F-00AA00C14882' xmlns:wsp='http://schemas.microsoft.com/office/word/2003/wordml/sp2' w:macrosPresent='no' w:embeddedObjPresent='no' w:ocxPresent='no' xml:space='preserve'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:ignoreElements w:val='http://schemas.microsoft.com/office/word/2003/wordml/sp2'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:DocumentProperties>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:Title>" & Me.NO_TITULO_ & "</o:Title>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:Author>" & Me.NO_AUTOR_ & "</o:Author>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:LastAuthor>" & Me.NO_TITULO_ & "</o:LastAuthor>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:Revision>1</o:Revision>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:TotalTime>0</o:TotalTime>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:Created>" & Date.Now.ToString("dd/mm/yyyy hh:MM:ss") & "</o:Created>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:LastSaved>" & Date.Now.ToString("dd/mm/yyyy hh:MM:ss") & "</o:LastSaved>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<o:Pages>1</o:Pages>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<o:Words>13</o:Words>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<o:Characters>75</o:Characters>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:Company>" & Me.NO_COMPANIA_ & "</o:Company>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<o:Lines>1</o:Lines>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<o:Paragraphs>1</o:Paragraphs>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:CharactersWithSpaces>87</o:CharactersWithSpaces>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<o:Version>1.0</o:Version>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</o:DocumentProperties>" & Microsoft.VisualBasic.vbCrLf)

        sb.Append("<w:fonts>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:defaultFonts w:ascii='" & FONT_.NO_FAMILIA & "' w:fareast='" & FONT_.NO_FAMILIA & "' w:h-ansi='" & FONT_.NO_FAMILIA & "' w:cs='" & FONT_.NO_FAMILIA & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:fonts>" & Microsoft.VisualBasic.vbCrLf)

        'Estilos
        sb.Append("<w:styles>" & Microsoft.VisualBasic.vbCrLf) 'Comienzo de estilo
        sb.Append("<w:latentStyles w:defLockedState='off' w:latentStyleCount='156'/>" & Microsoft.VisualBasic.vbCrLf)

        'Estilo de parrafo personalizado
        sb.Append("<w:style w:type='paragraph' w:default='on' w:styleId='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.ParrafoPredeterminado) & "'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:name w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.ParrafoPredeterminado) & "'/>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<w:rsid w:val='00A57F82'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:pPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:pStyle w:val='NuevoEstilo'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:jc w:val='both'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:pPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<wx:font wx:val='Arial'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:sz w:val='" & (FONT_.QT_TAMANO_LETRA * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:sz-cs w:val='" & (FONT_.QT_TAMANO_LETRA * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:lang w:val='ES' w:fareast='ES' w:bidi='AR-SA'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:style>" & Microsoft.VisualBasic.vbCrLf)

        'Estilos de los caracteres
        sb.Append("<w:style w:type='character' w:default='on' w:styleId='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.CaracterPredeterminado) & "'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:name w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.CaracterPredeterminado) & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:semiHidden/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:style>" & Microsoft.VisualBasic.vbCrLf)


        'Estilos de las listas
        sb.Append("<w:style w:type='list' w:default='on' w:styleId='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.ListaPredeterminado) & "'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:name w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.ListaPredeterminado) & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:semiHidden/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:style>" & Microsoft.VisualBasic.vbCrLf)

        'Estilo del Encabezado
        sb.Append("<w:style w:type='paragraph' w:styleId='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.EncabezadoPredeterminado) & "'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:name w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.EncabezadoPredeterminado) & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:rsid />" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:pPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:jc w:val='center'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:pPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<wx:font wx:val='Arial'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:sz w:val='" & (FONT_.QT_TAMANO_LETRA * 2).ToString & "'/>")
        sb.Append("<w:sz-cs w:val='" & (FONT_.QT_TAMANO_LETRA * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:style>" & Microsoft.VisualBasic.vbCrLf)

        'Estilos del Pie de pagina
        sb.Append("<w:style w:type='paragraph' w:styleId='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:name w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.PiePaginaPredeterminado) & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:basedOn w:val='Normal'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:rsid />" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:pPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:pStyle w:val='Piedepgina'/>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<w:tabs>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<w:tab w:val='center' w:pos='4252'/>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<w:tab w:val='right' w:pos='8504'/>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("</w:tabs>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:pPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<wx:font wx:val='" & FONT_.NO_FAMILIA & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:sz w:val='" & (FONT_.QT_TAMANO_LETRA * 2).ToString & "'/>")
        sb.Append("<w:sz-cs w:val='" & (FONT_.QT_TAMANO_LETRA * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:style>" & Microsoft.VisualBasic.vbCrLf)

        'Estilo de la tabla personalizada numero 1
        sb.Append("<w:style w:type='table' w:styleId='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.TablaPredeterminado) & "'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:name w:val='" & Constante_.Estilo_Predeterminado(E_ESTILO_PREDETERMINADO.TablaPredeterminado) & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:basedOn w:val='Tablanormal'/>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<w:rsid w:val='00FA0805'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<wx:font wx:val='" & FONT_.NO_FAMILIA & "'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:rPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:tblPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:tblInd w:w='0' w:type='dxa'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:tblBorders>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:top w:val='single' w:sz='4' wx:bdrwidth='10' w:space='0' w:color='4D4D4D'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:left w:val='single' w:sz='4' wx:bdrwidth='10' w:space='0' w:color='4D4D4D'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:bottom w:val='single' w:sz='4' wx:bdrwidth='10' w:space='0' w:color='4D4D4D'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:right w:val='single' w:sz='4' wx:bdrwidth='10' w:space='0' w:color='4D4D4D'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:insideH w:val='single' w:sz='4' wx:bdrwidth='10' w:space='0' w:color='4D4D4D'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:insideV w:val='single' w:sz='4' wx:bdrwidth='10' w:space='0' w:color='4D4D4D'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:tblBorders>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:tblCellMar>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:top w:w='0' w:type='dxa'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:left w:w='108' w:type='dxa'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:bottom w:w='0' w:type='dxa'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:right w:w='108' w:type='dxa'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:tblCellMar>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:tblPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:style>" & Microsoft.VisualBasic.vbCrLf)


        sb.Append("</w:styles>" & Microsoft.VisualBasic.vbCrLf) 'Fin de Estilo


        sb.Append("<w:docPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:view w:val='print'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:zoom w:percent='" & Me.QT_ESCALA_DE_IMPRESION_ & "'/>" & Microsoft.VisualBasic.vbCrLf)

        If FL_DOS_PAGINA_ = True Then
            sb.Append("<w:printTwoOnOne/>")
        End If

        sb.Append("<w:defaultTabStop w:val='720'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:hyphenationZone w:val='425'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:characterSpacingControl w:val='DontCompress'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:optimizeForBrowser/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:validateAgainstSchema/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:saveInvalidXML w:val='off'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:ignoreMixedContent w:val='off'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:alwaysShowPlaceholderText w:val='off'/>" & Microsoft.VisualBasic.vbCrLf)

        sb.Append("<w:footnotePr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:footnote w:type='separator'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:separator/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:footnote>" & Microsoft.VisualBasic.vbCrLf)

        sb.Append("<w:footnote w:type='continuation-separator'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:p >")
        sb.Append("<w:r>")
        sb.Append("<w:continuationSeparator/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:footnote>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:footnotePr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:endnotePr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:endnote w:type='separator'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:separator/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:endnote>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:endnote w:type='continuation-separator'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:continuationSeparator/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:endnote>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:endnotePr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:compat>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:breakWrappedTables/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:snapToGridInCell/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:wrapTextWithPunct/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:useAsianBreakRules/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:dontGrowAutofit/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:compat>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<wsp:rsids>")
        'sb.Append("<wsp:rsidRoot wsp:val='00F06F76'/>")
        'sb.Append("<wsp:rsid wsp:val='00137E87'/>")
        'sb.Append("<wsp:rsid wsp:val='0031406F'/>")
        'sb.Append("<wsp:rsid wsp:val='00371D21'/>")
        'sb.Append("<wsp:rsid wsp:val='003E6DAA'/>")
        'sb.Append("<wsp:rsid wsp:val='006145E1'/>")
        'sb.Append("<wsp:rsid wsp:val='009E12D2'/>")
        'sb.Append("<wsp:rsid wsp:val='00F06F76'/>")
        'sb.Append("</wsp:rsids>")
        sb.Append("</w:docPr>" & Microsoft.VisualBasic.vbCrLf)

        'Contenido
        sb.Append("<w:body>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<wx:sect>" & Microsoft.VisualBasic.vbCrLf)

        sb.Append(sb_contenido.ToString & Microsoft.VisualBasic.vbCrLf)


        'Encabezado
        sb.Append("<w:sectPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:hdr w:type='odd'>" & Microsoft.VisualBasic.vbCrLf)
        If Not ENCABEZADO_ Is Nothing Then
            sb.Append(ENCABEZADO_.A_Texto)
        End If
        sb.Append("</w:hdr>" & Microsoft.VisualBasic.vbCrLf)
        'Fin Encabezado

        'Pie de Pagina
        sb.Append("<w:ftr w:type='odd'>")
        If Not PIE_PAGINA_ Is Nothing Then
            sb.Append(PIE_PAGINA_.A_Texto)
        End If
        If Not PAGE_NUMBER_ Is Nothing Then
            sb.Append(PAGE_NUMBER_.A_Texto)
        End If


        sb.Append("</w:ftr>")
        'Pie de Pagina

        'Orientacion de la Pagina
        sb.Append("<w:pgSz w:w='" & CType(QT_ANCHO_HOJA_, Integer) & "' w:h='" & CType(QT_ALTO_HOJA_, Integer) & "'  w:orient='" & Constante_.Orientacion_Hoja(Me.NO_ORIENTACION_HOJA_) & "' />" & Microsoft.VisualBasic.vbCrLf)
        'Fin Orientacion de la Pagina

        sb.Append("<w:pgMar w:top='" & CType(Constante_.QT_MILIMETRO * QT_MARGEN_SUPERIOR_ML_, Integer) & "' w:right='" & CType(Constante_.QT_MILIMETRO * QT_MARGEN_DERECHO_ML_, Integer) & "' w:bottom='" & CType(Constante_.QT_MILIMETRO * QT_MARGEN_INFERIOR_ML_, Integer) & "' w:left='" & CType(Constante_.QT_MILIMETRO * QT_MARGEN_IZQUIERDO_ML_, Integer) & "' w:header='" & CType(Constante_.QT_MILIMETRO * QT_ALTO_ENCABEZADO_, Integer) & "' w:footer='" & CType(Constante_.QT_MILIMETRO * QT_ALTO_PIE_PAGINA_, Integer) & "' w:gutter='0'/>" & Microsoft.VisualBasic.vbCrLf)
        'sb.Append("<w:cols w:equalWidth='on' w:sep='on' w:space='1500'/>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<w:cols w:sep='on' w:space='" & Constante_.QT_ANCHO_COLUMNA_TAB_TWIP & "'/>" & Microsoft.VisualBasic.vbCrLf)
        If Not PAGE_NUMBER_ Is Nothing Then
            If PAGE_NUMBER_.NOT_FIRST_SHEET = True Then
                sb.Append("<w:titlePg/>")
            End If
        End If

        sb.Append("<w:docGrid w:line-pitch='360'/>" & Microsoft.VisualBasic.vbCrLf)

        '<w:printerSettings
        sb.Append("</w:sectPr>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</wx:sect>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</w:body>" & Microsoft.VisualBasic.vbCrLf)


        sb.Append("</w:wordDocument>")

    End Sub

    Public Function DISPLAY_REPORT() As String
        p_Carga()
        Return sb.ToString
    End Function

    Public Sub New(Optional ByVal SHEET_SIZE As E_TAMANO_HOJA = E_TAMANO_HOJA.A4, Optional ByVal DEFAULT_FONT__ As FONT = Nothing)
        Constante_ = New CONSTANTE
        NO_TITULO_ = "Reporte"
        NO_AUTOR_ = "Jonatán Abregu Chalco"
        NO_COMPANIA_ = "SOFJEOV"
        NO_ORIENTACION_HOJA_ = E_ORIENTACION.Vertical
        QT_ANCHO_HOJA_ = Constante_.QT_MILIMETRO * 210
        QT_ALTO_HOJA_ = Constante_.QT_MILIMETRO * 297
        QT_ALTO_ENCABEZADO_ = 12.5
        QT_ALTO_PIE_PAGINA_ = 12.5
        QT_MARGEN_SUPERIOR_ML_ = 25
        QT_MARGEN_INFERIOR_ML_ = 25
        QT_MARGEN_IZQUIERDO_ML_ = 30
        QT_MARGEN_DERECHO_ML_ = 30
        NO_TAMANO_HOJA = SHEET_SIZE
        QT_ESCALA_DE_IMPRESION_ = 85 'EN PORCENTAJES
        FL_DOS_PAGINA_ = False
        If DEFAULT_FONT__ Is Nothing Then
            FONT_ = New FONT(False, False, False, 10, "Arial")
        Else
            FONT_ = DEFAULT_FONT__
        End If

    End Sub

End Class
