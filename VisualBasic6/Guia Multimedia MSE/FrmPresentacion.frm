VERSION 5.00
Begin VB.Form FrmPresentacion 
   BackColor       =   &H80000001&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6855
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6810
   Icon            =   "FrmPresentacion.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmPresentacion.frx":0CCA
   ScaleHeight     =   6855
   ScaleWidth      =   6810
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   3000
      Left            =   4125
      Top             =   675
   End
End
Attribute VB_Name = "FrmPresentacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Click()

FrmPrincipal.Show
FrmPerfiles.Show
FrmPerfiles.Visible = False
Unload Me
End Sub

Private Sub Form_Load()
   CenterForm Me
  ExplodeForm Me, 5, 0 '(use form.BackColor)

End Sub

Private Sub Timer1_Timer()
FrmPrincipal.Show
Unload Me
End Sub
