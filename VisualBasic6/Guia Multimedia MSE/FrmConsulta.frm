VERSION 5.00
Begin VB.Form FrmSG 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Menú MSE - Secretaría General"
   ClientHeight    =   6795
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   11385
   Icon            =   "FrmConsulta.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmConsulta.frx":0ECA
   ScaleHeight     =   6795
   ScaleWidth      =   11385
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label Lblmenu 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sobre el Menú"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   435
      Left            =   5100
      MouseIcon       =   "FrmConsulta.frx":14E08C
      MousePointer    =   99  'Custom
      TabIndex        =   8
      Top             =   3150
      Width           =   2490
   End
   Begin VB.Label LblmenuSG 
      BackStyle       =   0  'Transparent
      Height          =   240
      Index           =   5
      Left            =   3825
      MouseIcon       =   "FrmConsulta.frx":14E1DE
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   1200
      Width           =   1440
   End
   Begin VB.Label LblmenuSG 
      BackStyle       =   0  'Transparent
      Height          =   240
      Index           =   4
      Left            =   3825
      MouseIcon       =   "FrmConsulta.frx":14E330
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   900
      Width           =   1365
   End
   Begin VB.Label LblmenuSG 
      BackStyle       =   0  'Transparent
      Height          =   240
      Index           =   3
      Left            =   2175
      MouseIcon       =   "FrmConsulta.frx":14E482
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   975
      Width           =   1590
   End
   Begin VB.Label LblmenuSG 
      BackStyle       =   0  'Transparent
      Height          =   315
      Index           =   2
      Left            =   75
      MouseIcon       =   "FrmConsulta.frx":14E5D4
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   1575
      Width           =   3240
   End
   Begin VB.Label LblmenuSG 
      BackStyle       =   0  'Transparent
      Height          =   240
      Index           =   1
      Left            =   150
      MouseIcon       =   "FrmConsulta.frx":14E726
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   1275
      Width           =   2940
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Height          =   240
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   3240
   End
   Begin VB.Label LblmenuSG 
      BackStyle       =   0  'Transparent
      Height          =   240
      Index           =   0
      Left            =   75
      MouseIcon       =   "FrmConsulta.frx":14E878
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   975
      Width           =   1740
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No olvide hacer click sobre las opciones del menú !!!"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmConsulta.frx":14E9CA
      MousePointer    =   99  'Custom
      TabIndex        =   0
      Top             =   6525
      Width           =   5025
   End
   Begin VB.Image ImgMenu 
      Height          =   480
      Left            =   4575
      Picture         =   "FrmConsulta.frx":14EB1C
      Top             =   3150
      Width           =   480
   End
   Begin VB.Image ImgAnterior 
      Height          =   465
      Left            =   10650
      MouseIcon       =   "FrmConsulta.frx":14F3E6
      MousePointer    =   99  'Custom
      Picture         =   "FrmConsulta.frx":14F538
      ToolTipText     =   "Regresar"
      Top             =   6225
      Width           =   675
   End
End
Attribute VB_Name = "FrmSG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
For I = 0 To LblmenuSG.Count - 1
    LblmenuSG(I).ForeColor = &H80&
Next I
End Sub

Private Sub ImgAnterior_Click()
Unload Me
FrmPerfiles.Show
End Sub

Private Sub ImgMenu_Click()
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\menu operativo.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal
End Sub




Private Sub Lblmenu_Click()

FrmVideo.MMControl1.DeviceType = "AVIVideo"
   FrmVideo.MMControl1.FileName = App.Path & "\CU-MenuSG.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal
End Sub

Private Sub LblmenuSG_Click(Index As Integer)
FrmVideo.MMControl1.DeviceType = "AVIVideo"
If Index = 0 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU6-RecepcionarExpedientes.avi"
  ElseIf Index = 1 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU5-AsignarAbogado.avi"
  ElseIf Index = 2 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU7-DerivarExpAbogado.avi"
  ElseIf Index = 3 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU03-Incompletos.avi"
  ElseIf Index = 4 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU-GraficoEstadisticos.avi"
  ElseIf Index = 5 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU-GraficoOtros.avi"
End If
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd


   FrmVideo.Show vbModal

End Sub


