VERSION 5.00
Begin VB.Form FrmPrincipal 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7470
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   8265
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "ytyu.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7470
   ScaleWidth      =   8265
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image ImgSalir 
      Height          =   540
      Left            =   7350
      MouseIcon       =   "ytyu.frx":0ECA
      MousePointer    =   99  'Custom
      Picture         =   "ytyu.frx":101C
      ToolTipText     =   "Salir"
      Top             =   6600
      Width           =   705
   End
   Begin VB.Image ImgPerfiles 
      Height          =   405
      Left            =   1800
      MouseIcon       =   "ytyu.frx":163B
      Picture         =   "ytyu.frx":178D
      Stretch         =   -1  'True
      Top             =   5850
      Width           =   405
   End
   Begin VB.Image ImgAcerca 
      Height          =   405
      Left            =   1800
      MouseIcon       =   "ytyu.frx":2657
      Picture         =   "ytyu.frx":27A9
      Stretch         =   -1  'True
      Top             =   4950
      Width           =   405
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Acceder al sistema ..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   510
      Index           =   1
      Left            =   2300
      MouseIcon       =   "ytyu.frx":3673
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   5850
      Width           =   4380
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Conocer un poco mas ... "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   510
      Index           =   0
      Left            =   2300
      MouseIcon       =   "ytyu.frx":37C5
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   4950
      Width           =   5190
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "¿Qué desea hacer?"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   660
      Left            =   500
      TabIndex        =   0
      Top             =   3750
      Width           =   5190
   End
   Begin VB.Image Image2 
      Height          =   7500
      Left            =   0
      Picture         =   "ytyu.frx":3917
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8300
   End
End
Attribute VB_Name = "FrmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Image2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
For I = 0 To LblOpcion.Count - 1
    LblOpcion(I).ForeColor = &H80&
Next I
End Sub




Private Sub ImgSalir_Click()
End
End Sub



Private Sub LblOpcion_Click(Index As Integer)

If Index = 0 Then
    Me.Visible = False
     FrmAcerca2.Show
 ElseIf Index = 1 Then
     Me.Visible = False
    FrmPerfiles.Show
 End If
End Sub

Private Sub LblOpcion_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
LblOpcion(Index).ForeColor = vbBlue
End Sub
