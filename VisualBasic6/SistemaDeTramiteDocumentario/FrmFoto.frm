VERSION 5.00
Begin VB.Form FrmFoto 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Foto"
   ClientHeight    =   8115
   ClientLeft      =   45
   ClientTop       =   450
   ClientWidth     =   7575
   Icon            =   "FrmFoto.frx":0000
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   7575
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdSale 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   6675
      Picture         =   "FrmFoto.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir"
      Top             =   7050
      Width           =   800
   End
End
Attribute VB_Name = "FrmFoto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdSale_Click()
Unload Me
End Sub

