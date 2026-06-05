VERSION 5.00
Begin VB.Form Form3 
   BackColor       =   &H00800080&
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9510
   ControlBox      =   0   'False
   LinkTopic       =   "Form3"
   ScaleHeight     =   7110
   ScaleWidth      =   9510
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture2 
      BackColor       =   &H00800080&
      BorderStyle     =   0  'None
      Height          =   372
      Left            =   675
      MouseIcon       =   "Neo.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "Neo.frx":030A
      ScaleHeight     =   375
      ScaleWidth      =   495
      TabIndex        =   1
      Top             =   4725
      Width           =   492
   End
   Begin VB.PictureBox Picture3 
      BackColor       =   &H00800080&
      BorderStyle     =   0  'None
      Height          =   372
      Left            =   600
      MouseIcon       =   "Neo.frx":0614
      MousePointer    =   99  'Custom
      Picture         =   "Neo.frx":091E
      ScaleHeight     =   375
      ScaleWidth      =   495
      TabIndex        =   0
      Top             =   5280
      Width           =   492
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Salir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF8080&
         Height          =   372
         Left            =   0
         MouseIcon       =   "Neo.frx":0C28
         MousePointer    =   99  'Custom
         TabIndex        =   8
         Top             =   0
         Width           =   1692
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Menú"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF8080&
         Height          =   372
         Left            =   1920
         MouseIcon       =   "Neo.frx":0F32
         MousePointer    =   99  'Custom
         TabIndex        =   7
         Top             =   0
         Width           =   1692
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Continuar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF8080&
         Height          =   372
         Left            =   3840
         MouseIcon       =   "Neo.frx":123C
         MousePointer    =   99  'Custom
         TabIndex        =   6
         Top             =   0
         Width           =   1692
      End
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   720
      MouseIcon       =   "Neo.frx":1546
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   6240
      Width           =   1692
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Menú"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   3840
      MouseIcon       =   "Neo.frx":1850
      MousePointer    =   99  'Custom
      TabIndex        =   10
      Top             =   6240
      Width           =   1692
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Continuar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   7080
      MouseIcon       =   "Neo.frx":1B5A
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   6240
      Width           =   1692
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cultura Neolítica"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   2400
      MouseIcon       =   "Neo.frx":1E64
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   240
      Width           =   3732
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   $"Neo.frx":216E
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   4692
      Left            =   4200
      TabIndex        =   4
      Top             =   960
      Width           =   4572
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   3252
      Left            =   480
      Picture         =   "Neo.frx":2382
      Stretch         =   -1  'True
      Top             =   960
      Width           =   3432
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Video  1 ""Agricultura"""
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   372
      Left            =   1200
      MouseIcon       =   "Neo.frx":E4E2
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   4800
      Width           =   2412
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Video  2 ""Agricultura"""
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   372
      Left            =   1200
      MouseIcon       =   "Neo.frx":E7EC
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   5280
      Width           =   2412
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Label2_Click()
Form5.Show
Form3.Hide

End Sub

Private Sub Label3_Click()
FrmVideo.Show
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\video.Avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd

End Sub

Private Sub Label4_Click()
FrmVideo.Show
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\video1.Avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd

End Sub



Private Sub Label6_Click()
End
End Sub
