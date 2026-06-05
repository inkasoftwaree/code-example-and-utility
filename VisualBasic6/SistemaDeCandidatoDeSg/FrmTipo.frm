VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmBuscaTipo 
   BackColor       =   &H80000004&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   1065
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7560
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Picture         =   "FrmTipo.frx":0000
   ScaleHeight     =   1065
   ScaleWidth      =   7560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Cbo 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      ItemData        =   "FrmTipo.frx":2C5A
      Left            =   825
      List            =   "FrmTipo.frx":2C5C
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   450
      Width           =   4770
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   5700
      TabIndex        =   3
      Top             =   150
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "acepta"
            Object.ToolTipText     =   "Aceptar"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin VB.Label LblEtiqueta 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Jurado Electoral Especial"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   825
      TabIndex        =   2
      Tag             =   "No"
      Top             =   150
      Width           =   2715
   End
   Begin VB.Label LblID 
      AutoSize        =   -1  'True
      BackColor       =   &H80000016&
      BackStyle       =   0  'Transparent
      Caption         =   "IDJEE"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   3900
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   150
      Visible         =   0   'False
      Width           =   540
   End
End
Attribute VB_Name = "FrmBuscaTipo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Estado As Integer
Private Tecla As Boolean
Private Sub PLlenarRegistros(Optional sLst As Boolean = False)
  Dim sConsulta As String
 
 If TConsulta.NOMBRE = "Jurado" Then
   sConsulta = "SELECT codigo, nombre FROM Jurados ORDER BY nombre"
   LblEtiqueta.Caption = "Jurado Electoral Especial"
  ElseIf TConsulta.NOMBRE = "TipoEstadoElecto" Then
   sConsulta = "SELECT codigo, nombre FROM TipoEstadoElecto ORDER BY nombre"
   LblEtiqueta.Caption = "ESTADO CANDIDATO"
  ElseIf TConsulta.NOMBRE = "Cargo" Then
   sConsulta = "SELECT codigo, nombre FROM TipoCandidato ORDER BY nombre"
   LblEtiqueta.Caption = "CARGO"
  ElseIf TConsulta.NOMBRE = "TipoOrganizacion" Then
   Call PLlenaComboOrganizacion(Cbo)
   LblEtiqueta.Caption = "Tipo de Organizacion"
   GoTo 10:
  ElseIf TConsulta.NOMBRE = "TipoLista" Then
   If TConsulta.ID = 1 Or TConsulta.ID = 2 Then
      Cbo.AddItem "REGIONAL"
      Cbo.ItemData(Cbo.NewIndex) = "1"
      Cbo.AddItem "PROVINCIAL"
      Cbo.ItemData(Cbo.NewIndex) = "2"
      Cbo.AddItem "DISTRITAL"
      Cbo.ItemData(Cbo.NewIndex) = "3"
     ElseIf TConsulta.ID = 3 Then
      Cbo.AddItem "PROVINCIAL"
      Cbo.ItemData(Cbo.NewIndex) = "2"
      Cbo.AddItem "DISTRITAL"
      Cbo.ItemData(Cbo.NewIndex) = "3"
   End If
   LblEtiqueta.Caption = "Tipo Lista"
   GoTo 10:
  ElseIf TConsulta.NOMBRE = "Region" Then
    sConsulta = "SELECT ubiregion AS codigo, region AS nombre FROM Ubigeo " & _
    "WHERE ubiprovincia = 0 ORDER BY region"
    LblEtiqueta.Caption = "Region"
  ElseIf TConsulta.NOMBRE = "Provincia" Then
   sConsulta = "SELECT ubiprovincia AS codigo, provincia AS nombre FROM Ubigeo " & _
   "WHERE (ubidistrito = 0) AND (ubiprovincia <> 0) AND ubiregion = '?' ORDER BY provincia"
   sConsulta = SQLParams(sConsulta, TConsulta.ID)
   LblEtiqueta.Caption = "Provincia"
  ElseIf TConsulta.NOMBRE = "Distrito" Then
   sConsulta = "SELECT ubidistrito AS codigo , distrito AS nombre FROM Ubigeo " & _
   "WHERE (ubidistrito <> 0) AND ubiregion = '?' AND ubiprovincia = '?' ORDER BY distrito"
   sConsulta = SQLParams(sConsulta, TConsulta.ID, TConsulta.IDD)
   LblEtiqueta.Caption = "Distrito"
  ElseIf TConsulta.NOMBRE = "Proceso" Then
   sConsulta = "SELECT CODIGO, NOMBRE FROM TipoProceso"
   LblEtiqueta.Caption = "Proceso"
   
 End If
 
  If RsC.State = adStateOpen Then RsC.Close
  RsC.Source = sConsulta
  RsC.Open
  Cbo.Clear
  If RsC.RecordCount > 0 Then RsC.MoveFirst
  For i = 0 To RsC.RecordCount - 1
      Cbo.AddItem "" & RsC!NOMBRE
      Cbo.ItemData(Cbo.NewIndex) = "" & RsC!CODIGO
      RsC.MoveNext
  Next i
  RsC.Close
10:
 If Cbo.ListCount = 0 Then Cbo.Enabled = False
End Sub

Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
        Case "acepta"
             If Cbo.ListIndex = -1 Then Exit Sub
             TConsulta.Pin = True
             TConsulta.ID = Val(Trim(LblID.Caption))
             TConsulta.NOMBRE = " " & Trim(Cbo.Text)
             Unload Me
        Case "sale":
             TConsulta.Pin = False
             Unload Me
    End Select
End Sub

Private Sub Cbo_Change()
   If Estado = 0 Then Exit Sub
   Static YaEstoy As Boolean
    On Local Error Resume Next
    If Not YaEstoy Then
        YaEstoy = True
        unCombo_Change Cbo.Text, Cbo
        YaEstoy = False
   End If
   Err = 0
   If Cbo.ListIndex <> -1 Then LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
End Sub

Private Sub Cbo_Click()

  If Estado = 0 Then Exit Sub
  If Cbo.ListIndex = -1 Then Exit Sub
  LblID.Caption = Cbo.ItemData(Cbo.ListIndex)

End Sub

Private Sub Cbo_GotFocus()
  Resp = SendMessageLong(Cbo.hwnd, &H14F, True, 0)
End Sub

Private Sub Cbo_KeyDown(KeyCode As Integer, Shift As Integer)
 unCombo_KeyDown KeyCode
  Tecla = False
End Sub

Private Sub Cbo_KeyPress(KeyAscii As Integer)
  unCombo_KeyPress KeyAscii
End Sub

Private Sub Cbo_LostFocus()

  unCombo_Change Cbo.Text, Cbo, True
  
End Sub

Private Sub Form_Activate()
  If Cbo.Enabled = True Then Cbo.SetFocus
End Sub



Private Sub Form_Load()
  Estado = 0
  Call PLlenarRegistros
  Tecla = False
  Barra.ImageList = FrmPrincipal.Imagen48
  Barra.Buttons("sale").Image = "sale"
  Barra.Buttons("acepta").Image = "si"
  Estado = 1
End Sub



Private Sub Form_Resize()
   Call PDibujaBorde(Me, 2)
End Sub
