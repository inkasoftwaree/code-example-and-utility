VERSION 5.00
Begin VB.Form FrmEnvioPersonal 
   BackColor       =   &H00C00000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   2400
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   11370
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Picture         =   "FrmEnvioPersonal.frx":0000
   ScaleHeight     =   2400
   ScaleWidth      =   11370
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CboEstado 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      ItemData        =   "FrmEnvioPersonal.frx":1CCA
      Left            =   675
      List            =   "FrmEnvioPersonal.frx":1CCC
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   1425
      Width           =   4860
   End
   Begin VB.ComboBox Cbo 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      ItemData        =   "FrmEnvioPersonal.frx":1CCE
      Left            =   525
      List            =   "FrmEnvioPersonal.frx":1CD0
      TabIndex        =   1
      Tag             =   "Dato"
      Text            =   "Cbo"
      Top             =   375
      Width           =   4560
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   700
      Left            =   10125
      Picture         =   "FrmEnvioPersonal.frx":1CD2
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Aceptar"
      Top             =   75
      Width           =   550
   End
   Begin VB.CheckBox ChkVisible 
      BackColor       =   &H00C00000&
      Caption         =   "VISIBLE"
      BeginProperty DataFormat 
         Type            =   4
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3082
         SubFormatType   =   8
      EndProperty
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
      Height          =   240
      Left            =   2250
      TabIndex        =   5
      Tag             =   "Dato"
      ToolTipText     =   "Pone visible o no visible el documento"
      Top             =   375
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   700
      Left            =   10725
      Picture         =   "FrmEnvioPersonal.frx":20DD
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir del Formulario"
      Top             =   75
      Width           =   550
   End
   Begin VB.Label LblEEstado 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Responsable"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   675
      TabIndex        =   8
      Tag             =   "No"
      Top             =   1125
      Width           =   1215
   End
   Begin VB.Label LblIDEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDEstado"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2700
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   1125
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.Image CmdMasEstado 
      Height          =   240
      Left            =   2175
      Picture         =   "FrmEnvioPersonal.frx":29A7
      ToolTipText     =   "Agrega otra area o institución"
      Top             =   1125
      Width           =   240
   End
   Begin VB.Label LblID 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDJEE"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   1950
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label LblEtiqueta 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Responsable"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   525
      TabIndex        =   0
      Tag             =   "No"
      Top             =   75
      Width           =   1215
   End
End
Attribute VB_Name = "FrmEnvioPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Estado As Integer
Private Sub PLlenarRegistros(Optional sCombo As Byte = 0)
 Dim sConsulta As String
    
 
 If sCombo = 1 Then GoTo 10
   sConsulta = "SELECT Personal.codigo AS codigo, TipoArea.nombre AS Area, " & _
   "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS nombre " & _
   "FROM Personal LEFT JOIN TipoCargo ON Personal.idcargo = TipoCargo.Codigo " & _
   "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo  " & _
   "ORDER BY Personal.idarea, Personal.orden "
 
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
 
 If sCombo = 2 Then GoTo 20
 
 
 
 
10:
 
 sConsulta = "SELECT Estado.codigo AS codigo, Estado.nombre AS nombre " & _
 "FROM Estado ORDER BY Estado.nombre "
 PConsulta 0, sConsulta
 cboEstado.Clear
 If RsC.RecordCount > 0 Then RsC.MoveFirst
 For i = 0 To RsC.RecordCount - 1
         cboEstado.AddItem "" & RsC!NOMBRE
         cboEstado.ItemData(cboEstado.NewIndex) = "" & RsC!Codigo
      RsC.MoveNext
  Next i
  RsC.Close

 If cboEstado.ListCount = 0 Then
    cboEstado.Enabled = False
   Else
    cboEstado.ListIndex = 0
 End If
 
 
20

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
End Sub

Private Sub Cbo_KeyPress(KeyAscii As Integer)
  unCombo_KeyPress KeyAscii
End Sub

Private Sub Cbo_LostFocus()

  unCombo_Change Cbo.Text, Cbo, True
  
End Sub

Private Sub CboEstado_Change()
  If Estado = 0 Then Exit Sub
  
  If cboEstado.ListIndex = -1 Then Exit Sub
  LblIDEstado.Caption = cboEstado.ItemData(cboEstado.ListIndex)

End Sub

Private Sub CboEstado_Click()
  If Estado = 0 Then Exit Sub
  
  If cboEstado.ListIndex = -1 Then Exit Sub
  LblIDEstado.Caption = cboEstado.ItemData(cboEstado.ListIndex)
End Sub


Private Sub ChkVisible_Click()
    If ChkVisible.Value = 1 Then
       ChkVisible.Caption = "VISIBLE"
      Else
       ChkVisible.Caption = "INVISIBLE"
    End If
End Sub

Private Sub CmdAceptar_Click()
 If Cbo.ListIndex = -1 Then Exit Sub
 If cboEstado.ListIndex = -1 Then Exit Sub
  
  TConsulta.Pin = True
  TConsulta.ID = Val(Trim(LblID.Caption))
  TConsulta.NOMBRE = Trim(Cbo.Text)
  TConsulta.IDD = cboEstado.ItemData(cboEstado.ListIndex)
  TConsulta.Criterio = Trim(cboEstado.Text)


  Unload Me
 
End Sub



Private Sub CmdMasEstado_Click()
   TConsulta.NOMBRE = "Estado"
   FrmClase.Show vbModal
   Call PLlenarRegistros(1)
   
   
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

  Call PLlenarRegistros
  If TConsulta.NOMBRE = "No" Then
     LblEEstado.Visible = False
     cboEstado.Visible = False
     CmdMasEstado.Visible = False
     Me.Width = 6500
     CmdAceptar.Left = 5175
     CmdSalir.Left = 5775
  End If
  TConsulta.NOMBRE = ""
  
  
  Estado = 1
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  If ChkVisible.Visible = False Then Unload Me
End Sub


