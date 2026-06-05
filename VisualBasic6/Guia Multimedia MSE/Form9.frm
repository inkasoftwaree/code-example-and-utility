VERSION 5.00
Begin VB.Form FrmAcerca 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   0  'None
   Caption         =   "Form9"
   ClientHeight    =   6960
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6930
   Icon            =   "Form9.frx":0000
   LinkTopic       =   "Form9"
   Picture         =   "Form9.frx":0ECA
   ScaleHeight     =   6960
   ScaleWidth      =   6930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image ImgAnterior 
      Height          =   465
      Left            =   2700
      MouseIcon       =   "Form9.frx":A0548
      MousePointer    =   99  'Custom
      Picture         =   "Form9.frx":A069A
      ToolTipText     =   "Regresar"
      Top             =   75
      Width           =   675
   End
End
Attribute VB_Name = "FrmAcerca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub ImgAnterior_Click()
Unload Me
FrmAcerca2.Show
End Sub
