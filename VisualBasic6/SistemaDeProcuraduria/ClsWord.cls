VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsInformeWord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'----------------------------------------------------
' Descripción de las propiedades de uso de la clase:
' Consulta: Consulta SQL que contiene los datos
' cnInt: conexión de la que vamos a colgar el recordset
' Fichero: Fichero donde tenemos la plantilla de datos
' Campos: es un array variant donde se ponen los títulos
'             de las columnas
' Titulo: Titulo del informe
'
' ¡Atención!: el array de campos y la consulta SQL deben
'                 corresponderse para que no haya problemas
'----------------------------------------------------
'Variables del informe:
Dim LoWord
Dim Hoja


'Dim ap As New Word.Application
Private mvarConsulta As String
Private mvarTitulo As String
Private mvarEncabezado As String
Private mvarPiedepagina As String
Private mvarCampos As Variant
'Private mvarFichero As String
'----------------------------------------------------

'----------------------------------------------------
'Propiedades del informe:

'Public Property Let Fichero(ByVal nValor As String)
'    mvarFichero = nValor
'End Property

Public Property Let CAMPOS(ByVal nValor As Variant)
    mvarCampos = Split(nValor, ",")
End Property

Public Property Let Consulta(ByVal nValor As String)
    mvarConsulta = nValor
End Property

Public Property Let TITULO(ByVal nValor As String)
    mvarTitulo = nValor
End Property
'-----------------------------------------------------
Public Property Let ENCABEZADO(ByVal nValor As String)
    mvarEncabezado = nValor
End Property
Public Property Let PIEDEPAGINA(ByVal nValor As String)
    mvarPiedepagina = nValor
End Property
'-----------------------------------------------------
'Métodos públicos del informe:
Public Sub Escribir()
    Set LoWord = CreateObject("Word.Application")
    Set Hoja = LoWord.Documents.Add
    'En el caso de que tengamos un fichero template
    'If Len(mvarFichero) > 0 Then
    '    ap.Documentsa.Add mvarFichero, , True
    'Else
    '    ap.Documents.Add
    'End If
    PonerTitulo
    RellenarTabla
End Sub
'-----------------------------------------------------

Private Sub PonerTitulo()
    'Dim ss
    'Set ss = Hoja.ActiveDocument
    With LoWord.Selection
        .ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
        .Font.Size = 14
        .Font.Bold = True
        .Font.Color = wdColorBlack
        .TypeText mvarTitulo
        .TypeParagraph
        .TypeParagraph
    End With
End Sub

Private Sub RellenarTabla()
    Dim contador As Integer
    'Dim Rs As New ADODB.Recordset
    Dim fila As Integer
    
    
    LoWord.ActiveDocument.PageSetup.Orientation = 1
    
    With LoWord.Selection
        'Centramos todo
        .ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
        .Font.Size = "10"
        .Font.Bold = True
        .Font.Color = wdColorBlack
        .Font.Name = "Tahoma"
        .Tables.Add .Range, 1, UBound(mvarCampos) + 1
        'Ponemos las propiedades de formato de la tabla
        .Tables(1).AllowAutoFit = True
        .Tables(1).AllowPageBreaks = False
        .Tables(1).Rows.Alignment = wdAlignRowCenter
        .Tables(1).AutoFitBehavior (0) '(wdAutoFitFixed)
        For contador = LBound(mvarCampos) To UBound(mvarCampos)
            .Tables(1).Cell(1, contador + 1).Select
            .Tables(1).Cell(1, contador + 1).VerticalAlignment = wdCellAlignVerticalCenter
            .TypeText mvarCampos(contador)
        Next
        Dim ObjConexion As New ClsConexion, Rs As New ADODB.Recordset
        Set Rs = ObjConexion.Consulta(mvarConsulta)
        'Rs.CursorLocation = adUseClient
        'Rs.Open mvarConsulta, cnInt, adOpenStatic, adLockReadOnly, 1
        Do Until Rs.EOF
            'Aumentamos una fila
            .Tables(1).Rows.Add
            fila = .Tables(1).Rows.Count
            .Tables(1).Borders.InsideLineStyle = wdLineStyleSingle
            For contador = 0 To Rs.Fields.Count - 1
                .Tables(1).Cell(fila, contador + 1).Range.Text = "" & Rs.Fields(contador).Value
                .Tables(1).Cell(fila, contador + 1).Borders.Enable = True
            Next
            Rs.MoveNext
        Loop
        
        'Ponemos el formato de la tabla
        .Tables(1).Rows(1).HeadingFormat = True
        .Tables(1).AutoFormat wdTableFormatProfessional, True, True, True, True, True, False, True, False, True
        
    End With
    'Rs.Close
    'Set Rs = Nothing
    
    
    LoWord.ActiveWindow.ActivePane.View.Type = wdPrintView
    
    LoWord.ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader 'wdSeekCurrentPageHeader
    LoWord.Selection.TypeText Text:=mvarEncabezado
    
    
    LoWord.ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter 'wdSeekCurrentPageHeader
    LoWord.Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    LoWord.Selection.TypeText Text:=mvarPiedepagina
    LoWord.ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    LoWord.Visible = True
    
    LoWord.WindowState = wdWindowStateMaximize
    LoWord.ActiveDocument.Activate
    
End Sub


