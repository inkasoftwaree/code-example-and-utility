VERSION 5.00
Begin VB.Form FrmBuscaTipo 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1125
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   6585
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   ForeColor       =   &H00000000&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   PaletteMode     =   2  'Custom
   ScaleHeight     =   1125
   ScaleWidth      =   6585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   5820
      Picture         =   "FrmBuscaClase.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir del Formulario"
      Top             =   225
      Width           =   600
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   5160
      Picture         =   "FrmBuscaClase.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Aceptar"
      Top             =   225
      Width           =   600
   End
   Begin VB.ComboBox Cbo 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      IntegralHeight  =   0   'False
      ItemData        =   "FrmBuscaClase.frx":0CD5
      Left            =   180
      List            =   "FrmBuscaClase.frx":0CD7
      TabIndex        =   1
      Tag             =   "Dato"
      Text            =   "Cbo"
      Top             =   480
      Width           =   4845
   End
   Begin VB.Label LblEtiqueta 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Jurado Electoral Especial"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Tag             =   "No"
      Top             =   180
      Width           =   2385
   End
   Begin VB.Label LblID 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDJEE"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4140
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   180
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
  
  If TConsulta.NOMBRE = "Region" Then
    sConsulta = "SELECT ubiregion AS codigo, region AS nombre FROM Ubigeo " & _
    "WHERE provincia IS NULL ORDER BY region"
    LblEtiqueta.Caption = "REGIÓN"
  ElseIf TConsulta.NOMBRE = "Provincia" Then
   sConsulta = "SELECT ubiprovincia AS codigo, provincia AS nombre FROM Ubigeo " & _
   "WHERE (distrito IS NULL) AND (ubiprovincia > 0) AND ubiregion = '?' ORDER BY provincia"
   sConsulta = SQLParams(sConsulta, TConsulta.ID)
   LblEtiqueta.Caption = "PROVINCIA"
  ElseIf TConsulta.NOMBRE = "Distrito" Then
   sConsulta = "SELECT ubidistrito AS codigo , distrito AS nombre FROM Ubigeo " & _
   "WHERE (ubidistrito > 0) AND ubiregion = '?' AND ubiprovincia = '?' ORDER BY distrito"
   sConsulta = SQLParams(sConsulta, TConsulta.ID, TConsulta.IDD)
   LblEtiqueta.Caption = "DISTRITO"
  ElseIf TConsulta.NOMBRE = "Documento" Then
   sConsulta = "SELECT codigo, nombre FROM TipoDocumento ORDER BY nombre "
   LblEtiqueta.Caption = "Tipo de Documento"
   Call PComboLargo(Cbo, 400)
  ElseIf TConsulta.NOMBRE = "TipoExpediente" Then
   sConsulta = "SELECT codigo, nombre FROM TipoExpediente ORDER BY nombre "
   LblEtiqueta.Caption = "TIPO EXPEDIENTE"
  ElseIf TConsulta.NOMBRE = "Materia" Then
   sConsulta = "SELECT codigo, nombre FROM Materia ORDER BY nombre "
   LblEtiqueta.Caption = "TIPO MATERIA"
  ElseIf TConsulta.NOMBRE = "Cargo" Then
   sConsulta = "SELECT codigo, nombre FROM Cargo ORDER BY nombre "
   LblEtiqueta.Caption = "TIPO CARGO"
  ElseIf TConsulta.NOMBRE = "Area" Then
   sConsulta = "SELECT codigo, nombre FROM Area ORDER BY nombre "
   LblEtiqueta.Caption = "AREA"
   Call PComboLargo(Cbo, 450)
  ElseIf TConsulta.NOMBRE = "Privilegio" Then
   sConsulta = "SELECT codigo, nombre FROM Privilegio ORDER BY nombre "
   LblEtiqueta.Caption = "PRIVILEGIO"
  ElseIf TConsulta.NOMBRE = "Estado" Then
   sConsulta = "SELECT codigo, nombre FROM Estado ORDER BY nombre "
   LblEtiqueta.Caption = "ESTADO"
  ElseIf TConsulta.NOMBRE = "Procedencia" Then
   sConsulta = "SELECT codigo, nombre FROM Procedencia ORDER BY nombre "
   LblEtiqueta.Caption = "PROCEDENCIA"
   Call PComboLargo(Cbo, 500)
  ElseIf TConsulta.NOMBRE = "Responsable" Then
   sConsulta = "SELECT Personal.codigo AS codigo, Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS nombre " & _
   "FROM Personal ORDER BY Personal.idarea, Personal.orden "
   LblEtiqueta.Caption = "RESPONSABLE"
   Call PComboLargo(Cbo, 500)
 End If
 
 
 PConsulta 0, sConsulta
 Cbo.Clear
 If RsC.RecordCount > 0 Then RsC.MoveFirst
 For i = 0 To RsC.RecordCount - 1
     Cbo.AddItem "" & RsC!NOMBRE
     Cbo.ItemData(Cbo.NewIndex) = "" & RsC!Codigo
     RsC.MoveNext
  Next i
  RsC.Close

  If Cbo.ListCount = 0 Then Cbo.Enabled = False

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

  TConsulta.Pin = True
  TConsulta.ID = Val(Trim(LblID.Caption))

  TConsulta.NOMBRE = Trim(Cbo.Text)
 
  If Tecla = True Then CmdAceptar.SetFocus
   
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
  Tecla = False
End Sub

Private Sub Cbo_LostFocus()

  unCombo_Change Cbo.Text, Cbo, True
  
  If Tecla = True Then Unload Me
End Sub



Private Sub CmdAceptar_Click()

  If Cbo.ListCount = 0 Then Exit Sub
  
  TConsulta.Pin = True
  TConsulta.ID = Val(Trim(LblID.Caption))
  TConsulta.NOMBRE = Trim(Cbo.Text)
 
  
  Unload Me
 
End Sub




Private Sub CmdSalir_Click()
   Unload Me
End Sub



Private Sub Form_Activate()
  If Cbo.Enabled = True Then Cbo.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
  Estado = 0
  Tecla = True
  Call PLlenarRegistros
  Estado = 1
  
End Sub

Private Sub Form_Resize()
 Call PDibujaBorde(Me, 2, vbWhite)

End Sub
