VERSION 5.00
Begin VB.Form FrmImprimir 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   900
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   6915
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   900
   ScaleWidth      =   6915
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancela 
      Appearance      =   0  'Flat
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   6120
      Picture         =   "FrmImprimir.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Revertir Operacion"
      Top             =   60
      Width           =   750
   End
   Begin VB.CommandButton CmdGraba 
      Appearance      =   0  'Flat
      Caption         =   "&Acepta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   5280
      Picture         =   "FrmImprimir.frx":1262
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Grabar"
      Top             =   60
      Width           =   750
   End
   Begin VB.OptionButton OptExpediente 
      Caption         =   "Imprimir Expediente seleccionado"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   280
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Value           =   -1  'True
      Width           =   5265
   End
   Begin VB.OptionButton OptExpediente 
      Caption         =   "Imprimir todos los expediente de la consulta"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   280
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   480
      Width           =   6240
   End
   Begin VB.Label LblConsultaEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblConsultaEscrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   75
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   1950
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.Label LblReporte 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblReporte"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   75
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   2550
      Visible         =   0   'False
      Width           =   915
   End
   Begin VB.Label LblCodigoExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblCodigoEscrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   75
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   1650
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.Label LblConsultaExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblConsultaExpediente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   75
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   2250
      Visible         =   0   'False
      Width           =   1905
   End
End
Attribute VB_Name = "FrmImprimir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdCancela_Click()
  Unload Me
  Set FrmImprimir = Nothing
End Sub

Private Sub CmdGraba_Click()

   Dim sCriterio As String

      If OptExpediente(0).Value = True Then
         Call PReporteExpediente(SQLParams(" AND Expediente.codigo = ? ", Val(Trim(LblCodigoExpediente.Caption))), "")
        ElseIf OptExpediente(1).Value = True Then
        If Trim(LblConsultaExpediente.Caption) = "" Then MsgBox ("Faltan Ingresar criterio"):   Exit Sub
         Call PReporteExpediente(LblConsultaExpediente.Caption, "")
      End If

  
End Sub

