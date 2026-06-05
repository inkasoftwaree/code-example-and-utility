VERSION 5.00
Begin VB.Form FrmTecnico 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6825
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11415
   Icon            =   "FrmOperativo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmOperativo.frx":0ECA
   ScaleHeight     =   6825
   ScaleWidth      =   11415
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label LblmenuTR 
      BackStyle       =   0  'Transparent
      Height          =   315
      Index           =   4
      Left            =   1425
      MouseIcon       =   "FrmOperativo.frx":134A14
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   900
      Width           =   1440
   End
   Begin VB.Label LblmenuTR 
      BackStyle       =   0  'Transparent
      Height          =   315
      Index           =   3
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":134B66
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   1800
      Width           =   1290
   End
   Begin VB.Label LblmenuTR 
      BackStyle       =   0  'Transparent
      Height          =   315
      Index           =   2
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":134CB8
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   1500
      Width           =   1290
   End
   Begin VB.Label LblmenuTR 
      BackStyle       =   0  'Transparent
      Height          =   315
      Index           =   1
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":134E0A
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   1200
      Width           =   1290
   End
   Begin VB.Label LblmenuTR 
      BackStyle       =   0  'Transparent
      Height          =   315
      Index           =   0
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":134F5C
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   975
      Width           =   1290
   End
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
      Left            =   4575
      MouseIcon       =   "FrmOperativo.frx":1350AE
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   3375
      Width           =   2640
   End
   Begin VB.Image ImgMenu 
      Height          =   480
      Left            =   4050
      MouseIcon       =   "FrmOperativo.frx":135200
      Picture         =   "FrmOperativo.frx":135352
      Top             =   3375
      Width           =   480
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
      ForeColor       =   &H00004080&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":135C1C
      MousePointer    =   99  'Custom
      TabIndex        =   0
      Top             =   6525
      Width           =   5025
   End
   Begin VB.Image ImgAnterior 
      Height          =   465
      Left            =   10650
      MouseIcon       =   "FrmOperativo.frx":135D6E
      MousePointer    =   99  'Custom
      Picture         =   "FrmOperativo.frx":135EC0
      ToolTipText     =   "Regresar"
      Top             =   6300
      Width           =   675
   End
End
Attribute VB_Name = "FrmTecnico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    For I = 0 To LblmenuTR.Count - 1
        LblmenuTR(I).ForeColor = &H80&
    Next I
End Sub

Private Sub ImgAnterior_Click()
    Unload Me
    FrmPerfiles.Show
End Sub







Private Sub Lblmenu_Click()
FrmVideo.MMControl1.DeviceType = "AVIVideo"

   FrmVideo.MMControl1.FileName = App.Path & "\CU-Menu OTDA.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal
End Sub

Private Sub LblmenuTR_Click(Index As Integer)
FrmVideo.MMControl1.DeviceType = "AVIVideo"
If Index = 0 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU-BuscarExpedientes.avi"
  ElseIf Index = 1 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU01-RegistroDeExpedientes.avi"
  ElseIf Index = 2 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU02-VincularExpedientes.avi"
  ElseIf Index = 3 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU04-Transferir.avi"
  ElseIf Index = 4 Then
   FrmVideo.MMControl1.FileName = App.Path & "\CU03-Incompletos.avi"
End If
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal

End Sub




