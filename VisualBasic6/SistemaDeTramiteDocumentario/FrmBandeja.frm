VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmBandeja1 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7620
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11190
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmBandeja.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   11190
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ListView Lsv1 
      Height          =   7125
      Left            =   1080
      TabIndex        =   1
      Top             =   300
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   12568
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      HoverSelection  =   -1  'True
      TextBackground  =   -1  'True
      _Version        =   393217
      ForeColor       =   0
      BackColor       =   16777215
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.CheckBox ChkChequeado 
      BackColor       =   &H00C00000&
      Caption         =   "&Seleccionar Todos"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   150
      Left            =   810
      TabIndex        =   0
      Top             =   0
      Width           =   2475
   End
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   3  'Align Left
      Height          =   7620
      Left            =   0
      Negotiate       =   -1  'True
      TabIndex        =   3
      Top             =   0
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   13441
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "conrecepcion"
            Object.ToolTipText     =   "Documentos recepcionados"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "agarra"
            Object.ToolTipText     =   "Recepcionar documentos seleccionados"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "actualiza"
            Object.ToolTipText     =   "Actualizar"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label LblTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H00C00000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   540
      TabIndex        =   2
      Top             =   0
      Width           =   11055
   End
End
Attribute VB_Name = "FrmBandeja1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Obj, Col, I As Integer

Private Sub Recibe(Optional strCriterio As String = "")

    Lsv1.ListItems.Clear

    Dim objMovimiento As clsMovimiento, Rs As ADODB.Recordset
    Set objMovimiento = New clsMovimiento
    Set Rs = objMovimiento.MuestraBandeja1(strCriterio)
    
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        For I = 1 To Rs.RecordCount
            Set Obj = Lsv1.ListItems.Add(I, , "" & Rs!Expediente)
            Obj.SubItems(1) = "" & Rs!Escrito

            Lsv1.ListItems(I).Tag = "" & Rs!Codigo
            Lsv1.ListItems(I).ToolTipText = ""
            Lsv1.ListItems(I).SmallIcon = "escritovalido"

            Obj.SubItems(2) = "" & Rs!Materia
            Obj.SubItems(3) = "" & Rs!Tipo & " " & Rs!Numero
            Obj.SubItems(4) = "" & Rs!Personal
            Obj.SubItems(5) = "" & Rs!fechaenvio
            Obj.SubItems(6) = "" & Rs!IDEXPEDIENTE

            Rs.MoveNext
        Next I
    End If

    Set objMovimiento = Nothing
    Set Rs = Nothing

End Sub

Private Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "conrecepcion"
        Unload Me
        Set FrmBandeja1 = Nothing
        Dim frmBandeja2 As frmBandeja2
        Set frmBandeja2 = New frmBandeja2
        FrmBusca.TipoConsulta = ConsultaConBandeja
        frmBandeja2.Show vbModal
    Case "agarra"
        Call Recepciona
    Case "actualiza"
        Call Recibe
    Case "sale": Unload Me
    End Select
End Sub

Private Sub ChkChequeado_Click()
    
    If ChkChequeado.Value = 1 Then
        For I = 1 To Lsv1.ListItems.Count
            Lsv1.ListItems(I).Checked = True
        Next I
    ElseIf ChkChequeado.Value = 0 Then
        For I = 1 To Lsv1.ListItems.Count
            Lsv1.ListItems(I).Checked = False
        Next I
    End If
    
End Sub


Private Sub Recepciona()
    
    Dim intCodigo As Integer, intResultado As Integer ', intIDExpediente As Integer
    Dim objMovimiento As clsMovimiento
    Set objMovimiento = New clsMovimiento
    
    For I = 1 To Lsv1.ListItems.Count
        If Lsv1.ListItems(I).Checked = True Then
            intCodigo = 0 & Lsv1.ListItems(I).Tag
            'intIDExpediente = 0 & Lsv1.ListItems(i).ListSubItems(6)
            intResultado = objMovimiento.RecepcionaBandeja1(intCodigo)
        End If
    Next I
    
    Call Recibe
    ChkChequeado.Value = 0
    Set objMovimiento = Nothing
    
    
    
End Sub

Private Sub Form_Load()
    Dim objFunciones As ClsFunciones
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    Set objFunciones = Nothing
    
    Me.Caption = "" & "DOCUMENTOS POR RECEPCIONAR DE " & TUsuario.NombreCompleto
    
    
    Barrita.ImageList = FrmDibujos.Image48
    Barrita.Buttons("conrecepcion").Image = "bandeja"
    Barrita.Buttons("agarra").Image = "agarra"
    Barrita.Buttons("actualiza").Image = "actualiza"
    Barrita.Buttons("sale").Image = "sale"
    
    Lsv1.ColumnHeaders.Clear
    Lsv1.CheckBoxes = True
    
    Lsv1.ColumnHeaderIcons = FrmDibujos.Image16
    
    Lsv1.SmallIcons = FrmDibujos.Image16
    
    Lsv1.Icons = FrmDibujos.Image16
    
    Set Col = Lsv1.ColumnHeaders.Add(, , "Expediente", 1900, lvwColumnLeft) '1
    Set Col = Lsv1.ColumnHeaders.Add(, , "Escrito", 900, lvwColumnLeft) '2
    Set Col = Lsv1.ColumnHeaders.Add(, , "Materia", 1800, lvwColumnLeft) '3
    Set Col = Lsv1.ColumnHeaders.Add(, , "Documento", 1900, lvwColumnLeft) '4
    Set Col = Lsv1.ColumnHeaders.Add(, , "Enviado por", 2000, lvwColumnLeft) '5
    Set Col = Lsv1.ColumnHeaders.Add(, , "Fecha Envio", 2250, lvwColumnLeft) '6
    Set Col = Lsv1.ColumnHeaders.Add(, , "IDExpediente", 0, lvwColumnLeft)  '7
    
    Lsv1.View = lvwReport
    Lsv1.Gridlines = True
    
    Call Recibe
    Me.Refresh
End Sub

Private Sub Form_Resize()
    Call PosicionarControles
End Sub

Private Sub Lsv1_DblClick()
    
    If Lsv1.ListItems.Count = 0 Then Exit Sub
    FrmDocumento.Accion = Nada
    FrmDocumento.MoverCursor 0 & Val(Lsv1.ListItems(Lsv1.SelectedItem.Index).Tag)
    Me.Visible = False
    FrmDocumento.Show vbModal
    Me.Visible = True
    
    'Call BasConsulta.PActualizarDocumento(" AND Documento.codigo = '" & 0 & Val(Lsv1.ListItems(Lsv1.SelectedItem.Index).Tag) & "' ")
    
    
    '  frmDocumento.FraObservacion.Enabled = False
    '  frmDocumento.txtNota.Locked = True
    '
    '  Me.Visible = False
    '  frmDocumento.Show vbModal
    '  FrmBandeja1.Show vbModal
    
End Sub
Private Sub PosicionarControles()
    
    LblTitulo.Move Barrita.Width, 0, Me.Width - Barrita.Width
    ChkChequeado.Move Barrita.Width, 0
    
    Lsv1.Move Barrita.Width, LblTitulo.Top + LblTitulo.Height, Me.Width - Barrita.Width, Me.Height - (LblTitulo.Height + 100)
    'Lsv2B.Move 0, LblTitulo2.Top + LblTitulo2.Height, Me.Width, Me.Height * 0.211956522
    
    'LblTitulo3.Move 0, Lsv2B.Top + Lsv2B.Height, Me.Width
    'Lsv3.Move 0, LblTitulo3.Top + LblTitulo3.Height, Me.Width, Me.Height * 0.204710145
    
    'FraBotones.Move Me.Width - FraBotones.Width - 50, Lsv3.Top + Lsv3.Height + 30
    
    'LblTotal.Move 0, Lsv3.Top + Lsv3.Height + 30
    'Maximiza.Move Me.Width - Maximiza.Width - 30
    'Restaura.Move Me.Width - Restaura.Width - 30
    
End Sub
