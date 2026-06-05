VERSION 5.00
Begin VB.Form FrmAcerca2 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6975
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6960
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   Picture         =   "Form1.frx":0ECA
   ScaleHeight     =   6975
   ScaleWidth      =   6960
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image ImgAnterior 
      Height          =   465
      Left            =   2700
      MouseIcon       =   "Form1.frx":9F4EC
      MousePointer    =   99  'Custom
      Picture         =   "Form1.frx":9F63E
      ToolTipText     =   "Regresar"
      Top             =   75
      Width           =   675
   End
   Begin VB.Image ImgSiguiente 
      Height          =   465
      Left            =   3450
      MouseIcon       =   "Form1.frx":9FA34
      MousePointer    =   99  'Custom
      Picture         =   "Form1.frx":9FB86
      ToolTipText     =   "Siguiente"
      Top             =   75
      Width           =   675
   End
End
Attribute VB_Name = "FrmAcerca2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Label1_Click()
Unload Me
End Sub

Private Sub Image1_Click()

End Sub

Private Sub ImgAnterior_Click()
Unload Me
FrmPrincipal.Show
End Sub

Private Sub ImgSiguiente_Click()
Unload Me
FrmAcerca.Show
End Sub
