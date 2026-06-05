VERSION 5.00
Begin VB.Form FrmConsulta 
   Caption         =   "Menú MTD -  Perfil Consulta"
   ClientHeight    =   6795
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11385
   Icon            =   "FrmConsultae.frx":0000
   LinkTopic       =   "Form1"
   Picture         =   "FrmConsultae.frx":0ECA
   ScaleHeight     =   6795
   ScaleWidth      =   11385
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image Img1 
      Height          =   480
      Left            =   825
      MouseIcon       =   "FrmConsultae.frx":11C4DC
      Picture         =   "FrmConsultae.frx":11C62E
      Top             =   3975
      Width           =   480
   End
   Begin VB.Image Img3 
      Height          =   480
      Left            =   825
      MouseIcon       =   "FrmConsultae.frx":11CEF8
      Picture         =   "FrmConsultae.frx":11D04A
      Top             =   5025
      Width           =   480
   End
   Begin VB.Label Label8 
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
      Left            =   150
      MouseIcon       =   "FrmConsultae.frx":11D914
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   3300
      Width           =   2820
   End
   Begin VB.Image Img4 
      Height          =   480
      Left            =   825
      MouseIcon       =   "FrmConsultae.frx":11DA66
      Picture         =   "FrmConsultae.frx":11DBB8
      Top             =   5550
      Width           =   480
   End
   Begin VB.Image Img2 
      Height          =   480
      Left            =   825
      MouseIcon       =   "FrmConsultae.frx":11E482
      Picture         =   "FrmConsultae.frx":11E5D4
      Top             =   4500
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
      MouseIcon       =   "FrmConsultae.frx":11EE9E
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   6525
      Width           =   5025
   End
   Begin VB.Image ImgMenu 
      Height          =   480
      Left            =   4050
      MouseIcon       =   "FrmConsultae.frx":11EFF0
      Picture         =   "FrmConsultae.frx":11F142
      Top             =   2175
      Width           =   480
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
      Left            =   3075
      MouseIcon       =   "FrmConsultae.frx":11FA0C
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   3300
      Width           =   315
   End
   Begin VB.Image ImgAnterior 
      Height          =   540
      Left            =   10575
      MouseIcon       =   "FrmConsultae.frx":11FB5E
      MousePointer    =   99  'Custom
      Picture         =   "FrmConsultae.frx":11FCB0
      ToolTipText     =   "Regresar"
      Top             =   6150
      Width           =   705
   End
   Begin VB.Label LblConsultar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   4350
      MouseIcon       =   "FrmConsultae.frx":120225
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   900
      Width           =   1365
   End
   Begin VB.Label LblEnviados 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   2250
      MouseIcon       =   "FrmConsultae.frx":120377
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   975
      Width           =   1440
   End
   Begin VB.Label LblPendientes 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmConsultae.frx":1204C9
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   1275
      Width           =   1665
   End
   Begin VB.Label LblBuscar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   240
      Left            =   75
      MouseIcon       =   "FrmConsultae.frx":12061B
      MousePointer    =   99  'Custom
      TabIndex        =   0
      Top             =   975
      Width           =   1665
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
      Left            =   1350
      MouseIcon       =   "FrmConsultae.frx":12076D
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   4050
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
      Left            =   1320
      MouseIcon       =   "FrmConsultae.frx":1208BF
      MousePointer    =   99  'Custom
      TabIndex        =   10
      Top             =   5100
      Width           =   6465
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
      Index           =   4
      Left            =   1320
      MouseIcon       =   "FrmConsultae.frx":120A11
      MousePointer    =   99  'Custom
      TabIndex        =   8
      Top             =   5625
      Width           =   3645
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
      Left            =   1320
      MouseIcon       =   "FrmConsultae.frx":120B63
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   4575
      Width           =   6375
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
      MouseIcon       =   "FrmConsultae.frx":120CB5
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   2175
      Width           =   2490
   End
End
Attribute VB_Name = "FrmConsulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    For I = 0 To LblOpcion.Count - 1
        LblOpcion(I).ForeColor = &H80&
    Next I
End Sub

Private Sub Img1_Click()
    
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
        FrmVideo.MMControl1.FileName = App.Path & "\menu consulta.avi"
    ElseIf Index = 1 Then
        FrmVideo.MMControl1.FileName = App.Path & "\visualizar.avi"
    ElseIf Index = 2 Then
        FrmVideo.MMControl1.FileName = App.Path & "\documentos internos.avi"
    ElseIf Index = 3 Then
        FrmVideo.MMControl1.FileName = App.Path & "\documentos externos.avi"
    ElseIf Index = 4 Then
        FrmVideo.MMControl1.FileName = App.Path & "\visor.avi"
    End If
    FrmVideo.MMControl1.Command = "open"
    FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
    
    
    FrmVideo.Show vbModal
    
End Sub

Private Sub LblOpcion_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    LblOpcion(Index).ForeColor = vbBlue
End Sub

Private Sub LblPendientes_Click()
    FrmVideo.MMControl1.DeviceType = "AVIVideo"
    FrmVideo.MMControl1.FileName = App.Path & "\pendientes.avi"
    FrmVideo.MMControl1.Command = "open"
    FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
    FrmVideo.Show vbModal
End Sub
