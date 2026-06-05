VERSION 5.00
Begin VB.Form frmNotas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "-"
   ClientHeight    =   6360
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9585
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmTexto.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6360
   ScaleWidth      =   9585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancela 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   8685
      Picture         =   "FrmTexto.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Cancelar"
      Top             =   5265
      Width           =   800
   End
   Begin VB.TextBox TxtTexto 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5115
      Left            =   75
      MaxLength       =   8000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   75
      Width           =   9465
   End
   Begin VB.CommandButton cmdAcepta 
      Appearance      =   0  'Flat
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   135
      Picture         =   "FrmTexto.frx":2594
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Grabar"
      Top             =   5265
      Width           =   800
   End
End
Attribute VB_Name = "frmNotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ObjFunciones As ClsFunciones
Public Acepta As Boolean
Public Texto As String
Public Titulo As String
Private Sub cmdAcepta_Click()
    Hide
    DoEvents
    Texto = TxtTexto.Text
    Acepta = True
    
End Sub
Private Sub CmdCancela_Click()
    Hide
    DoEvents
    Texto = TxtTexto.Text
    Acepta = False
End Sub
'Public Property Get Texto() As String
'    Texto = TxtTexto.Text
'End Property
'Public Property Get Codigo() As Integer
'    ' ......
'End Property
Private Sub Form_Resize()
    If Not Me.WindowState = vbMinimized Then
        TxtTexto.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight - (cmdAcepta.Height + 200)
    End If
End Sub
Private Sub Form_Activate()
    If TxtTexto.Visible = True Then TxtTexto.SetFocus
End Sub

Private Sub Form_Load()
    Set ObjFunciones = New ClsFunciones
    Call ObjFunciones.QuitarMenuFormulario(Me.hwnd)
    Me.Caption = Titulo
    TxtTexto.Text = Texto
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then
       CmdCancela.Value = True
    Else
       Unload Me
       Set ObjFunciones = Nothing
    End If
End Sub
'Public Sub Parametros(Campo As ECampo, intTamanoCampo As Integer, intCodigo As Integer, strValor As String, Optional strTitulo)
'    CampoAActualizar = Campo
'    intCodigoExpediente = intCodigo
'    TxtTexto.Text = strValor
'    TxtTexto.MaxLength = intTamanoCampo
'    Me.Caption = strTitulo
'End Sub

