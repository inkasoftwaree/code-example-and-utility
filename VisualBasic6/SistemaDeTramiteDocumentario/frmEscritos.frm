VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmEscritos 
   Caption         =   "Form1"
   ClientHeight    =   5295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9210
   LinkTopic       =   "Form1"
   ScaleHeight     =   5295
   ScaleWidth      =   9210
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   3  'Align Left
      Height          =   660
      Left            =   0
      Negotiate       =   -1  'True
      TabIndex        =   0
      Top             =   0
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   1164
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "recibe"
            Object.ToolTipText     =   "Anexar escritos"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ListView Lsv 
      Height          =   5280
      Left            =   825
      TabIndex        =   1
      Top             =   0
      Width           =   8340
      _ExtentX        =   14711
      _ExtentY        =   9313
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   0
      BackColor       =   14737632
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Left            =   8475
      TabIndex        =   2
      Top             =   4650
      Width           =   165
   End
End
Attribute VB_Name = "frmEscritos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Obj, I As Integer
Public intCodigoExpediente As Integer

Public Sub MuestraEscrito(Optional intCodigo As Integer = 0, Optional intCodigoGenerado As Integer = 0)
    
    Dim strSql As String
    Lsv.ListItems.Clear
    If intCodigo <= 0 Then
        intCodigo = intCodigoExpediente
    Else
        intCodigoExpediente = intCodigo
    End If
    
    strSql = "Select Documento.codigo AS Codigo, " & _
    "Case When Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + " & _
    "CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "Documento.numero As numero, " & _
    "Documento.recurrente AS recurrente, Documento.cargo As cargo " & _
    "From Documento  " & _
    "Where Documento.idexpediente = " & intCodigo & " ORDER BY Documento.escritonumero DESC, " & _
    "Documento.escritoletra Desc"
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    
    '0 Nada
    '1 Grabado
    '2 Eliminar
    
    If Rs.RecordCount <> 0 Then
        
        Rs.MoveFirst
        
        For I = 1 To Rs.RecordCount
            
            Set Obj = Lsv.ListItems.Add(I, , "" & "" & Rs!Escrito)
            Lsv.ListItems(I).Tag = "" & Rs!Codigo
            Lsv.ListItems(I).SmallIcon = "escritovalido"
            Obj.SubItems(1) = "" & Rs!Recurrente & " - " & Rs!Cargo
            
            Obj.SubItems(2) = 0 ' Codigo Enlace
            
            Lsv.ListItems(I).Checked = False
            
            Rs.MoveNext
            
        Next I
        
    End If
    'Esperar
    
    strSql = "Select Enlace.codigo AS Codigo, Enlace.idgenerados, Enlace.iddocumento  " & _
    "From Enlace " & _
    "Where Enlace.idgenerados = " & intCodigoGenerado & " Order By Enlace.iddocumento"
    
    Set Rs = objConexion.Consulta(strSql)
    
    '0 Nada
    '1 Grabado
    '2 Eliminar
    Dim J As Integer
    
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        
        For I = 0 To Rs.RecordCount - 1
            For J = 1 To Lsv.ListItems.Count
                If Rs!iddocumento = Val(Lsv.ListItems(J).Tag) Then
                    Lsv.ListItems(J).Checked = True
                    Lsv.ListItems(J).SubItems(2) = "" & Rs!Codigo
                    Lsv.ListItems(J).ForeColor = vbRed
                End If
            Next J
            Rs.MoveNext
        Next I
        
    End If
    
    
    Set objConexion = Nothing
    
End Sub

Private Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "recibe"
        Dim objConexion As ClsConexion, strSql As String, Rs As ADODB.Recordset, intResultado As Integer
        Set objConexion = New ClsConexion
        For I = 1 To Lsv.ListItems.Count
            If Lsv.ListItems(I).Checked = True Then
                strSql = "Select codigo From Enlace Where iddocumento = " & Val(Lsv.ListItems(I).Tag) & _
                " And idgenerados = " & Val(lblCodigo.Caption)  ' Val(Lsv.ListItems(i).SubItems(2))
                Set Rs = objConexion.Consulta(strSql)
                If Rs.RecordCount = 0 Then
                    strSql = "Insert Into Enlace (idexpediente, idgenerados, iddocumento) " & _
                    "Values (" & intCodigoExpediente & "," & Val(lblCodigo.Caption) & "," & _
                    Val(Lsv.ListItems(I).Tag) & ")"
                    intResultado = objConexion.Actualizacion(strSql)
                End If
            ElseIf Lsv.ListItems(I).Checked = False And Lsv.ListItems(I).ForeColor = vbRed Then
                strSql = "Delete From Enlace Where codigo = " & Val(Lsv.ListItems(I).SubItems(2))
                intResultado = objConexion.Actualizacion(strSql)
            End If
        Next I
        Set objConexion = Nothing
        MuestraEscrito intCodigoExpediente, Val(lblCodigo.Caption)
        
    Case "sale":
        Unload Me
    End Select
    
End Sub


Private Sub Form_Load()
    
    Dim objFunciones As ClsFunciones
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    Set objFunciones = Nothing
    
    Dim Col
    Lsv.ColumnHeaders.Clear
    Lsv.CheckBoxes = True
    
    Lsv.ColumnHeaderIcons = FrmDibujos.Image48
    
    Lsv.SmallIcons = FrmDibujos.Image16
    Lsv.Icons = FrmDibujos.Image16
    
    Set Col = Lsv.ColumnHeaders.Add(, , "Escrito", 1600, lvwColumnLeft) '4
    Set Col = Lsv.ColumnHeaders.Add(, , "Recurrente", 5000, lvwColumnLeft) '3
    Set Col = Lsv.ColumnHeaders.Add(, , "CodigoEnlace", 0, lvwColumnLeft)   '3
    
    Lsv.View = lvwReport
    Lsv.Gridlines = True
    
    Barrita.ImageList = FrmDibujos.Image48
    Barrita.Buttons("recibe").Image = "agarra"
    Barrita.Buttons("sale").Image = "sale"
    
End Sub



Private Sub Form_Resize()
    Call PosicionarControles
End Sub


Private Sub PosicionarControles()
    
    ' ChkChequeado.Move Barrita.Width, 0
    
    ' Lsv.Move Barrita.Width, LblTitulo.Top + LblTitulo.Height, Me.Width - Barrita.Width, Me.Height - (LblTitulo.Height + 100)
    
End Sub
