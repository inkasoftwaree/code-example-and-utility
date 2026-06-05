VERSION 5.00
Object = "{C1A8AF28-1257-101B-8FB0-0020AF039CA3}#1.1#0"; "MCI32.OCX"
Begin VB.Form FrmVideo 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Videos"
   ClientHeight    =   9150
   ClientLeft      =   30
   ClientTop       =   270
   ClientWidth     =   12135
   Icon            =   "videos.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9150
   ScaleWidth      =   12135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   8265
      Left            =   0
      Negotiate       =   -1  'True
      ScaleHeight     =   8235
      ScaleWidth      =   13260
      TabIndex        =   1
      Top             =   0
      Width           =   13290
   End
   Begin MCI.MMControl MMControl1 
      Height          =   405
      Left            =   5025
      TabIndex        =   0
      Top             =   8625
      Width           =   1950
      _ExtentX        =   3440
      _ExtentY        =   714
      _Version        =   393216
      BorderStyle     =   0
      RecordMode      =   0
      BackVisible     =   0   'False
      StepVisible     =   0   'False
      RecordVisible   =   0   'False
      EjectVisible    =   0   'False
      DeviceType      =   ""
      FileName        =   ""
   End
   Begin VB.Image ImgAnterior 
      Height          =   465
      Left            =   11250
      MouseIcon       =   "videos.frx":0ECA
      MousePointer    =   99  'Custom
      Picture         =   "videos.frx":101C
      ToolTipText     =   "Regresar"
      Top             =   8550
      Width           =   675
   End
End
Attribute VB_Name = "FrmVideo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub Form_Activate()
MMControl1.Command = "play"
End Sub

Private Sub ImgAnterior_Click()
Unload Me
End Sub

'Private Sub Command1_Click()
'Unload Me
'End Sub
'
'Private Sub Command2_Click()
'MMControl1.Command = "stop"
'MMControl1.Command = "close"
'End Sub

'Private Sub Label1_Click()
'MMControl1.Command = "play"
'End Sub
Private Sub Picture1_Click()

End Sub
