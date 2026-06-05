VERSION 5.00
Begin VB.Form Form6 
   BackColor       =   &H00800080&
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9510
   ControlBox      =   0   'False
   LinkTopic       =   "Form6"
   ScaleHeight     =   7110
   ScaleWidth      =   9510
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   492
      Left            =   4200
      TabIndex        =   2
      Top             =   1800
      Width           =   2052
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   492
      Left            =   4200
      TabIndex        =   1
      Top             =   2760
      Width           =   2052
   End
   Begin VB.TextBox Text3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   492
      Left            =   4200
      TabIndex        =   0
      Top             =   3720
      Width           =   2052
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Continuar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   7080
      MouseIcon       =   "lenguaje.frx":0000
      MousePointer    =   99  'Custom
      TabIndex        =   13
      Top             =   6360
      Width           =   1692
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Menú"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   3840
      MouseIcon       =   "lenguaje.frx":030A
      MousePointer    =   99  'Custom
      TabIndex        =   12
      Top             =   6360
      Width           =   1692
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   372
      Left            =   720
      MouseIcon       =   "lenguaje.frx":0614
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   6360
      Width           =   1692
   End
   Begin VB.Image Image1 
      Height          =   705
      Left            =   2640
      Picture         =   "lenguaje.frx":091E
      Top             =   240
      Width           =   4245
   End
   Begin VB.Image Image2 
      Height          =   480
      Left            =   840
      MouseIcon       =   "lenguaje.frx":181A
      MousePointer    =   99  'Custom
      Picture         =   "lenguaje.frx":1B24
      Top             =   1800
      Width           =   480
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Sonido 1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   492
      Left            =   1680
      MouseIcon       =   "lenguaje.frx":1F66
      MousePointer    =   99  'Custom
      TabIndex        =   10
      Top             =   1800
      Width           =   2052
   End
   Begin VB.Image Image6 
      Height          =   480
      Left            =   840
      MouseIcon       =   "lenguaje.frx":2270
      MousePointer    =   99  'Custom
      Picture         =   "lenguaje.frx":257A
      Top             =   2760
      Width           =   480
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Sonido 2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   492
      Left            =   1680
      MouseIcon       =   "lenguaje.frx":29BC
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   2760
      Width           =   2052
   End
   Begin VB.Image Image7 
      Height          =   480
      Left            =   840
      MouseIcon       =   "lenguaje.frx":2CC6
      MousePointer    =   99  'Custom
      Picture         =   "lenguaje.frx":2FD0
      Top             =   3840
      Width           =   480
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Sonido 3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   492
      Left            =   1680
      MouseIcon       =   "lenguaje.frx":3412
      MousePointer    =   99  'Custom
      TabIndex        =   8
      Top             =   3840
      Width           =   2052
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "gutural"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   492
      Left            =   3720
      TabIndex        =   7
      Top             =   5040
      Width           =   1212
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "lenguaje"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   492
      Left            =   2040
      TabIndex        =   6
      Top             =   5040
      Width           =   1332
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "balbuceo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   492
      Left            =   5280
      TabIndex        =   5
      Top             =   5040
      Width           =   1332
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Corregir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   492
      Left            =   6960
      TabIndex        =   4
      Top             =   3720
      Width           =   1332
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Después de escuchar los Sonidos, elegí una de las tres palabras propuestas y escribílas en las cajas de texto."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   1812
      Left            =   6720
      TabIndex        =   3
      Top             =   1680
      Width           =   1932
   End
End
Attribute VB_Name = "Form6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
 Const SND_ASYNC = &H1         '  play asynchronously
 Const SND_LOOP = &H8         '  loop the sound until next sndPlaySound

Dim sonido

Private Sub Image2_Click()
sonido = sndPlaySound(App.Path & "\gutu.wav", SND_ASYNC)
End Sub







Private Sub Image6_Click()
sonido = sndPlaySound(App.Path & "\mina.wav", SND_ASYNC)
End Sub

Private Sub Image7_Click()
sonido = sndPlaySound(App.Path & "\arabe.wav", SND_ASYNC)
End Sub

Private Sub Label1_Click()
sonido = sndPlaySound(App.Path & "\gutu.wav", SND_ASYNC)
End Sub

Private Sub Label2_Click()
sonido = sndPlaySound(App.Path & "\mina.wav", SND_ASYNC)
End Sub

Private Sub Label3_Click()

sonido = sndPlaySound(App.Path & "\arabe.wav", SND_ASYNC)
End Sub

Private Sub Label7_Click()
If LCase(Text1.Text) = "gutural" Then
Text1.Text = "¡Correcto!"
Else
Text1.Text = "Incorrecto"
End If

If LCase(Text2.Text) = "balbuceo" Then
Text2.Text = "¡Correcto!"
Else
Text2.Text = "Incorrecto"
End If

If LCase(Text3.Text) = "lenguaje" Then
Text3.Text = "¡Correcto!"
Else
Text3.Text = "Incorrecto"
End If

End Sub


Private Sub Label10_Click()
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text1.SetFocus

Form6.Hide
End Sub

Private Sub Label11_Click()
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text1.SetFocus
Form8.Show
Form6.Hide
End Sub

Private Sub Label9_Click()
End
End Sub
