VERSION 5.00
Begin VB.Form Form2 
   BackColor       =   &H00800080&
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9510
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   ScaleHeight     =   7110
   ScaleWidth      =   9510
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture3 
      BackColor       =   &H00800080&
      BorderStyle     =   0  'None
      Height          =   372
      Left            =   480
      MouseIcon       =   "Paleo.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "Paleo.frx":030A
      ScaleHeight     =   375
      ScaleWidth      =   495
      TabIndex        =   3
      Top             =   5280
      Width           =   492
   End
   Begin VB.PictureBox Picture2 
      BackColor       =   &H00800080&
      BorderStyle     =   0  'None
      Height          =   372
      Left            =   480
      MouseIcon       =   "Paleo.frx":0614
      MousePointer    =   99  'Custom
      Picture         =   "Paleo.frx":091E
      ScaleHeight     =   375
      ScaleWidth      =   495
      TabIndex        =   2
      Top             =   4800
      Width           =   492
   End
   Begin VB.PictureBox Picture4 
      BackColor       =   &H00800080&
      BorderStyle     =   0  'None
      Height          =   372
      Left            =   480
      MouseIcon       =   "Paleo.frx":0C28
      MousePointer    =   99  'Custom
      Picture         =   "Paleo.frx":0F32
      ScaleHeight     =   375
      ScaleWidth      =   495
      TabIndex        =   1
      Top             =   6240
      Width           =   492
   End
   Begin VB.PictureBox Picture5 
      BackColor       =   &H00800080&
      BorderStyle     =   0  'None
      Height          =   372
      Left            =   480
      MouseIcon       =   "Paleo.frx":123C
      MousePointer    =   99  'Custom
      Picture         =   "Paleo.frx":1546
      ScaleHeight     =   375
      ScaleWidth      =   495
      TabIndex        =   0
      Top             =   5760
      Width           =   492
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
      Left            =   7320
      MouseIcon       =   "Paleo.frx":1850
      MousePointer    =   99  'Custom
      TabIndex        =   12
      Top             =   6240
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
      Left            =   5400
      MouseIcon       =   "Paleo.frx":1B5A
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   6240
      Width           =   1692
   End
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
      Left            =   3600
      MouseIcon       =   "Paleo.frx":1E64
      MousePointer    =   99  'Custom
      TabIndex        =   10
      Top             =   6240
      Width           =   1692
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cultura Paleolítica"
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
      Left            =   2160
      MouseIcon       =   "Paleo.frx":216E
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   120
      Width           =   3732
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   $"Paleo.frx":2478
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
      Height          =   4452
      Left            =   4200
      TabIndex        =   8
      Top             =   840
      Width           =   4932
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   3252
      Left            =   240
      Picture         =   "Paleo.frx":252D
      Stretch         =   -1  'True
      Top             =   840
      Width           =   3732
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Video  ""Fuego"""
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
      Left            =   1080
      MouseIcon       =   "Paleo.frx":841D
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   5280
      Width           =   2412
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Video  ""Caza"""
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
      Left            =   1080
      MouseIcon       =   "Paleo.frx":8727
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   4800
      Width           =   2412
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Video  ""Arte"""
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
      Left            =   1080
      MouseIcon       =   "Paleo.frx":8A31
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   6240
      Width           =   2412
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Video  ""Herramientas"""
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
      Left            =   1080
      MouseIcon       =   "Paleo.frx":8D3B
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   5760
      Width           =   2412
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Label10_Click()
Form3.Show
Form2.Hide
End Sub

Private Sub Label3_Click()

FrmVideo.Show
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\video.Avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hWnd

End Sub

Private Sub Label4_Click()

FrmVideo.Show
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\CNPlot.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hWnd

End Sub

Private Sub Label5_Click()

FrmVideo.Show
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\video1.Avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hWnd

End Sub

Private Sub Label6_Click()

FrmVideo.Show
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\video.Avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hWnd

End Sub

Private Sub Label8_Click()
End
End Sub


