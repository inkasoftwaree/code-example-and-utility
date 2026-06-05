VERSION 5.00
Begin VB.Form FrmConsultas 
   ClientHeight    =   4065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4065
   ScaleWidth      =   8400
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox UserControlX1 
      Height          =   3870
      Left            =   120
      ScaleHeight     =   3810
      ScaleWidth      =   8115
      TabIndex        =   0
      Top             =   120
      Width           =   8175
   End
End
Attribute VB_Name = "FrmConsultas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Unload(Cancel As Integer)
  frmIngresos.Text1.SetFocus
  Unload Me
End Sub

