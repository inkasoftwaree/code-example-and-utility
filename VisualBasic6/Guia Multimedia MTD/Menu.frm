VERSION 5.00
Begin VB.Form FrmPerfiles 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   0  'None
   ClientHeight    =   7500
   ClientLeft      =   -15
   ClientTop       =   -15
   ClientWidth     =   8295
   ControlBox      =   0   'False
   ForeColor       =   &H00404080&
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   8295
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image ImgAnterior 
      Height          =   540
      Left            =   7200
      MouseIcon       =   "Menu.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "Menu.frx":0152
      ToolTipText     =   "Regresar"
      Top             =   6600
      Width           =   705
   End
   Begin VB.Image Image3 
      Height          =   600
      Left            =   3300
      MouseIcon       =   "Menu.frx":06C7
      MousePointer    =   99  'Custom
      Picture         =   "Menu.frx":0819
      Stretch         =   -1  'True
      Top             =   600
      Width           =   600
   End
   Begin VB.Image Image2 
      Height          =   405
      Left            =   2100
      MouseIcon       =   "Menu.frx":16E3
      Picture         =   "Menu.frx":1835
      Stretch         =   -1  'True
      Top             =   4875
      Width           =   405
   End
   Begin VB.Image Image1 
      Height          =   405
      Left            =   2100
      MouseIcon       =   "Menu.frx":26FF
      Picture         =   "Menu.frx":2851
      Stretch         =   -1  'True
      Top             =   4050
      Width           =   405
   End
   Begin VB.Image ImgAcerca 
      Height          =   405
      Left            =   2100
      MouseIcon       =   "Menu.frx":371B
      Picture         =   "Menu.frx":386D
      Stretch         =   -1  'True
      Top             =   3150
      Width           =   405
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Técnico de OTDA"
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
      Left            =   2625
      MouseIcon       =   "Menu.frx":4737
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   3075
      Width           =   3600
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "¿Cuál es su perfil?"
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
      Left            =   375
      TabIndex        =   8
      Top             =   1950
      Width           =   4995
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Consulta"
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
      Index           =   3
      Left            =   2625
      MouseIcon       =   "Menu.frx":4889
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   4875
      Width           =   1875
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Operativo"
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
      Index           =   2
      Left            =   2700
      MouseIcon       =   "Menu.frx":49DB
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   3975
      Width           =   2040
   End
   Begin VB.Label LblOpcion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ingrese al"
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
      Index           =   0
      Left            =   450
      MouseIcon       =   "Menu.frx":4B2D
      MousePointer    =   99  'Custom
      TabIndex        =   5
      Top             =   600
      Width           =   2595
   End
   Begin VB.Label lblactividades 
      BackStyle       =   0  'Transparent
      Caption         =   "Actividades:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   735
      Left            =   3975
      TabIndex        =   4
      Top             =   8700
      Width           =   2535
   End
   Begin VB.Label lblComapara 
      BackStyle       =   0  'Transparent
      Caption         =   "Comparaciones"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   735
      Left            =   3975
      MouseIcon       =   "Menu.frx":4C7F
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   7875
      Width           =   3375
   End
   Begin VB.Label lblRed 
      BackStyle       =   0  'Transparent
      Caption         =   "Red Conceptual"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   735
      Left            =   150
      MouseIcon       =   "Menu.frx":4F89
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   7950
      Width           =   3735
   End
   Begin VB.Label lblNeo 
      BackStyle       =   0  'Transparent
      Caption         =   "Cultura Neolítica"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   735
      Left            =   300
      MouseIcon       =   "Menu.frx":5293
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   8625
      Width           =   3735
   End
   Begin VB.Label lblcontinuar 
      BackStyle       =   0  'Transparent
      Caption         =   "Continuar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   735
      Left            =   7200
      MouseIcon       =   "Menu.frx":559D
      MousePointer    =   99  'Custom
      TabIndex        =   0
      Top             =   8475
      Width           =   2055
   End
   Begin VB.Image Image4 
      Height          =   7500
      Left            =   0
      Picture         =   "Menu.frx":58A7
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8295
   End
End
Attribute VB_Name = "FrmPerfiles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Image3_Click()
   FrmVideo.MMControl1.DeviceType = "AVIVideo"
   FrmVideo.MMControl1.FileName = App.Path & "\ingresar.avi"
   FrmVideo.MMControl1.Command = "open"
   FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd

   FrmVideo.Show vbModal
End Sub

Private Sub Image4_Click()
FrmTecnico.Show vbModal
End Sub

Private Sub Image5_Click()
FrmTecnico.Show vbModal
End Sub

Private Sub Image7_Click()
 FrmVideo.Show vbModal
End Sub

Private Sub ImgSalir_Click()
End
End Sub

Private Sub Image4_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
For I = 0 To LblOpcion.Count - 1
    LblOpcion(I).ForeColor = &H80&
Next I
End Sub

Private Sub ImgAnterior_Click()
Me.Visible = False
FrmPrincipal.Show
End Sub

Private Sub LblAcceso_Click()
   FrmVideo.Show vbModal
   
FrmVideo.MMControl1.DeviceType = "AVIVideo"
FrmVideo.MMControl1.FileName = App.Path & "\video.Avi"
FrmVideo.MMControl1.Command = "open"
FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd
End Sub

Private Sub LblAcerca_Click()
FrmAcerca.Show vbModal
End Sub




Private Sub LblOpcion_Click(Index As Integer)
If Index = 0 Then
   FrmVideo.MMControl1.DeviceType = "AVIVideo"
   FrmVideo.MMControl1.FileName = App.Path & "\ingresar.avi"
   FrmVideo.MMControl1.Command = "open"
   FrmVideo.MMControl1.hWndDisplay = FrmVideo.Picture1.hwnd


   FrmVideo.Show vbModal
 ElseIf Index = 1 Then
   FrmTecnico.Show vbModal
    ElseIf Index = 2 Then
  FrmOperativo.Show
    ElseIf Index = 3 Then
  FrmConsulta.Show vbModal
 End If
End Sub

Private Sub LblOpcion_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
LblOpcion(Index).ForeColor = vbBlue
End Sub
