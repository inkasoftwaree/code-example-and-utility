VERSION 5.00
Begin VB.Form FrmTecnico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Menú MTD- Perfil Técnico Registrador OTDA"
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
   Begin VB.Image Img1 
      Height          =   480
      Left            =   750
      MouseIcon       =   "FrmOperativo.frx":11B1DC
      Picture         =   "FrmOperativo.frx":11B32E
      Top             =   3525
      Width           =   480
   End
   Begin VB.Image Img3 
      Height          =   480
      Left            =   750
      MouseIcon       =   "FrmOperativo.frx":11BBF8
      Picture         =   "FrmOperativo.frx":11BD4A
      Top             =   4575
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
      MouseIcon       =   "FrmOperativo.frx":11C614
      MousePointer    =   99  'Custom
      TabIndex        =   12
      Top             =   6525
      Width           =   5025
   End
   Begin VB.Image ImgAnterior 
      Height          =   540
      Left            =   10650
      MouseIcon       =   "FrmOperativo.frx":11C766
      MousePointer    =   99  'Custom
      Picture         =   "FrmOperativo.frx":11C8B8
      ToolTipText     =   "Regresar"
      Top             =   6225
      Width           =   705
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "!!!"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   3000
      MouseIcon       =   "FrmOperativo.frx":11CE2D
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   2850
      Width           =   315
   End
   Begin VB.Image Img2 
      Height          =   480
      Left            =   750
      MouseIcon       =   "FrmOperativo.frx":11CF7F
      Picture         =   "FrmOperativo.frx":11D0D1
      Top             =   4050
      Width           =   480
   End
   Begin VB.Image Img5 
      Height          =   480
      Left            =   750
      MouseIcon       =   "FrmOperativo.frx":11D99B
      Picture         =   "FrmOperativo.frx":11DAED
      Top             =   5625
      Width           =   480
   End
   Begin VB.Image Img4 
      Height          =   480
      Left            =   750
      MouseIcon       =   "FrmOperativo.frx":11E3B7
      Picture         =   "FrmOperativo.frx":11E509
      Top             =   5100
      Width           =   480
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tips adicionales"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":11EDD3
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   2850
      Width           =   2820
   End
   Begin VB.Image ImgMenu 
      Height          =   480
      Left            =   4050
      MouseIcon       =   "FrmOperativo.frx":11EF25
      Picture         =   "FrmOperativo.frx":11F077
      Top             =   2025
      Width           =   480
   End
   Begin VB.Label LblDespachar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   4350
      MouseIcon       =   "FrmOperativo.frx":11F941
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   1200
      Width           =   2865
   End
   Begin VB.Label LblConsultar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   4425
      MouseIcon       =   "FrmOperativo.frx":11FA93
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   900
      Width           =   2715
   End
   Begin VB.Label LblEnviados 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   2250
      MouseIcon       =   "FrmOperativo.frx":11FBE5
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   900
      Width           =   1290
   End
   Begin VB.Label LblTransferir 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":11FD37
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   1500
      Width           =   1290
   End
   Begin VB.Label LblRegistrar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":11FE89
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   1200
      Width           =   1290
   End
   Begin VB.Label LblBuscar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmOperativo.frx":11FFDB
      MousePointer    =   99  'Custom
      TabIndex        =   0
      Top             =   900
      Width           =   1290
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sobre la visualización del documento"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Index           =   1
      Left            =   1250
      MouseIcon       =   "FrmOperativo.frx":12012D
      MousePointer    =   99  'Custom
      TabIndex        =   14
      Top             =   3600
      Width           =   5160
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sobre la codificación de documentos externos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Index           =   3
      Left            =   1250
      MouseIcon       =   "FrmOperativo.frx":12027F
      MousePointer    =   99  'Custom
      TabIndex        =   13
      Top             =   4650
      Width           =   6465
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sobre la codificación de documentos internos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Index           =   2
      Left            =   1250
      MouseIcon       =   "FrmOperativo.frx":1203D1
      MousePointer    =   99  'Custom
      TabIndex        =   10
      Top             =   4125
      Width           =   6375
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sobre el visor de reportes"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Index           =   5
      Left            =   1250
      MouseIcon       =   "FrmOperativo.frx":120523
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   5700
      Width           =   3645
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sobre el remitente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Index           =   4
      Left            =   1250
      MouseIcon       =   "FrmOperativo.frx":120675
      MousePointer    =   99  'Custom
      TabIndex        =   8
      Top             =   5175
      Width           =   2565
   End
   Begin VB.Label LblOpcion 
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
      ForeColor       =   &H00000080&
      Height          =   435
      Index           =   0
      Left            =   4575
      MouseIcon       =   "FrmOperativo.frx":1207C7
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   2025
      Width           =   2640
   End
End
Attribute VB_Name = "FrmTecnico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    For I = 0 To LblOpcion.Count - 1
        LblOpcion(I).ForeColor = &H80&
    Next I
End Sub

Private Sub ImgAnterior_Click()
    Unload Me
    FrmPerfiles.Show
End Sub

Private Sub LblBuscar_Click()
    FrmVideo.MMControl1.DeviceType = "AVIVideo"
    FrmVideo.MMControl1.FileName = App.Path & "\buscar.avi"
    FrmVideo.MMControl1.Command = "open"
    FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
    FrmVideo.Show vbModal
End Sub

Private Sub LblConsultar_Click()
    FrmVideo.MMControl1.DeviceType = "AVIVideo"
    FrmVideo.MMControl1.FileName = App.Path & "\consultar correspondencia.avi"
    FrmVideo.MMControl1.Command = "open"
    FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
    FrmVideo.Show vbModal
End Sub

Private Sub LblDespachar_Click()
    FrmVideo.MMControl1.DeviceType = "AVIVideo"
    FrmVideo.MMControl1.FileName = App.Path & "\despachar correspondencia.avi"
    FrmVideo.MMControl1.Command = "open"
    FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
    FrmVideo.Show vbModal
End Sub

Private Sub LblEnviados_Click()
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\enviados.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal
End Sub


Private Sub LblOpcion_Click(Index As Integer)
FrmVideo.MMControl1.DeviceType = "AVIVideo"

If Index = 0 Then
   FrmVideo.MMControl1.FileName = App.Path & "\menu TecnicoRegistrador OTDA.avi"
  ElseIf Index = 1 Then
   FrmVideo.MMControl1.FileName = App.Path & "\visualizar.avi"
  ElseIf Index = 2 Then
   FrmVideo.MMControl1.FileName = App.Path & "\documentos internos.avi"
  ElseIf Index = 3 Then
   FrmVideo.MMControl1.FileName = App.Path & "\documentos externos.avi"
  ElseIf Index = 4 Then
   FrmVideo.MMControl1.FileName = App.Path & "\remitente.avi"
  ElseIf Index = 5 Then
   FrmVideo.MMControl1.FileName = App.Path & "\visor.avi"
   
End If
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd


   FrmVideo.Show vbModal
End Sub

Private Sub LblOpcion_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
LblOpcion(Index).ForeColor = vbBlue
End Sub

Private Sub LblRegistrar_Click()

   
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\registrar.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal
End Sub


Private Sub LblTransferir_Click()

   
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\transferir.avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
   FrmVideo.Show vbModal
End Sub
