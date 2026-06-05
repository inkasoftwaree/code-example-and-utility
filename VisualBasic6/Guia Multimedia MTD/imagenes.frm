VERSION 5.00
Begin VB.Form Form8 
   BackColor       =   &H00800000&
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9510
   ControlBox      =   0   'False
   LinkTopic       =   "Form8"
   ScaleHeight     =   7110
   ScaleWidth      =   9510
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label Label3 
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
      Left            =   360
      MouseIcon       =   "imagenes.frx":0000
      MousePointer    =   99  'Custom
      TabIndex        =   8
      Top             =   6480
      Width           =   1692
   End
   Begin VB.Label Label2 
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
      MouseIcon       =   "imagenes.frx":030A
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   6480
      Width           =   1692
   End
   Begin VB.Label Label5 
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
      MouseIcon       =   "imagenes.frx":0614
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   6480
      Width           =   1692
   End
   Begin VB.Image Image1 
      Height          =   705
      Left            =   1200
      Picture         =   "imagenes.frx":091E
      Top             =   120
      Width           =   4245
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   4440
      TabIndex        =   5
      Top             =   5640
      Width           =   1812
   End
   Begin VB.Label Label20 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Neolítico"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   492
      Left            =   2400
      TabIndex        =   4
      Top             =   1080
      Width           =   1932
   End
   Begin VB.Label Label19 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Paleolítico"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   492
      Left            =   480
      TabIndex        =   3
      Top             =   1080
      Width           =   1932
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   $"imagenes.frx":1802
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   972
      Left            =   5760
      TabIndex        =   2
      Top             =   840
      Width           =   3252
   End
   Begin VB.Label Label11 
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
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   492
      Left            =   6360
      TabIndex        =   1
      Top             =   5640
      Width           =   1332
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      DragIcon        =   "imagenes.frx":1893
      DragMode        =   1  'Automatic
      Height          =   1092
      Left            =   5760
      OLEDragMode     =   1  'Automatic
      Picture         =   "imagenes.frx":1CD5
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   1212
   End
   Begin VB.Image Image6 
      BorderStyle     =   1  'Fixed Single
      DragIcon        =   "imagenes.frx":DE35
      DragMode        =   1  'Automatic
      Height          =   1092
      Left            =   7080
      OLEDragMode     =   1  'Automatic
      Picture         =   "imagenes.frx":E277
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   1212
   End
   Begin VB.Image Image7 
      BorderStyle     =   1  'Fixed Single
      DragIcon        =   "imagenes.frx":185D8
      DragMode        =   1  'Automatic
      Height          =   1092
      Left            =   5760
      OLEDragMode     =   1  'Automatic
      Picture         =   "imagenes.frx":18A1A
      Stretch         =   -1  'True
      Top             =   3120
      Width           =   1212
   End
   Begin VB.Image Image8 
      BorderStyle     =   1  'Fixed Single
      DragIcon        =   "imagenes.frx":22FB7
      DragMode        =   1  'Automatic
      Height          =   1092
      Left            =   7080
      OLEDragMode     =   1  'Automatic
      Picture         =   "imagenes.frx":233F9
      Stretch         =   -1  'True
      Top             =   3120
      Width           =   1212
   End
   Begin VB.Image Image9 
      BorderStyle     =   1  'Fixed Single
      DragIcon        =   "imagenes.frx":30FD8
      DragMode        =   1  'Automatic
      Height          =   1092
      Left            =   5760
      OLEDragMode     =   1  'Automatic
      Picture         =   "imagenes.frx":3141A
      Stretch         =   -1  'True
      Top             =   4320
      Width           =   1212
   End
   Begin VB.Image Image10 
      BorderStyle     =   1  'Fixed Single
      DragIcon        =   "imagenes.frx":40B56
      DragMode        =   1  'Automatic
      Height          =   1092
      Left            =   7080
      OLEDragMode     =   1  'Automatic
      Picture         =   "imagenes.frx":40F98
      Stretch         =   -1  'True
      Top             =   4320
      Width           =   1212
   End
   Begin VB.Image Image11 
      BorderStyle     =   1  'Fixed Single
      Height          =   1452
      Left            =   720
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   1452
   End
   Begin VB.Image Image12 
      BorderStyle     =   1  'Fixed Single
      Height          =   1452
      Left            =   720
      Stretch         =   -1  'True
      Top             =   3120
      Width           =   1452
   End
   Begin VB.Image Image13 
      BorderStyle     =   1  'Fixed Single
      Height          =   1452
      Left            =   720
      Stretch         =   -1  'True
      Top             =   4680
      Width           =   1452
   End
   Begin VB.Image Image14 
      BorderStyle     =   1  'Fixed Single
      Height          =   1452
      Left            =   2640
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   1452
   End
   Begin VB.Image Image15 
      BorderStyle     =   1  'Fixed Single
      Height          =   1452
      Left            =   2640
      Stretch         =   -1  'True
      Top             =   3120
      Width           =   1452
   End
   Begin VB.Image Image16 
      BorderStyle     =   1  'Fixed Single
      Height          =   1452
      Left            =   2640
      Stretch         =   -1  'True
      Top             =   4680
      Width           =   1452
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Rehacer"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   492
      Left            =   7800
      TabIndex        =   0
      Top             =   5640
      Width           =   1332
   End
End
Attribute VB_Name = "Form8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim bien As Integer
Private Sub Image11_DragDrop(Source As Control, X As Single, Y As Single)
Image11.Picture = Source
Source.Visible = False
End Sub

Private Sub Image12_DragDrop(Source As Control, X As Single, Y As Single)
Image12.Picture = Source
Source.Visible = False
End Sub

Private Sub Image13_DragDrop(Source As Control, X As Single, Y As Single)
Image13.Picture = Source
Source.Visible = False
End Sub

Private Sub Image14_DragDrop(Source As Control, X As Single, Y As Single)
Image14.Picture = Source
Source.Visible = False
End Sub

Private Sub Image15_DragDrop(Source As Control, X As Single, Y As Single)
Image15.Picture = Source
Source.Visible = False
End Sub

Private Sub Image16_DragDrop(Source As Control, X As Single, Y As Single)
Image16.Picture = Source
Source.Visible = False
End Sub



Private Sub Label1_Click()
Image11.Picture = Nothing
Image12.Picture = Nothing
Image13.Picture = Nothing
Image14.Picture = Nothing
Image15.Picture = Nothing
Image16.Picture = Nothing
Image6.Visible = True
Image7.Visible = True
Image8.Visible = True
Image9.Visible = True
Image2.Visible = True
Image10.Visible = True
End Sub

Private Sub Label11_Click()
If Image11.Picture = Image6.Picture Or Image11.Picture = Image7.Picture Or Image11.Picture = Image9.Picture Then
bien = bien + 1
Else
Image11.Picture = Nothing

End If

If Image12.Picture = Image6.Picture Or Image12.Picture = Image7.Picture Or Image12.Picture = Image9.Picture Then
bien = bien + 1
Else
Image12.Picture = Nothing

End If

If Image13.Picture = Image6.Picture Or Image13.Picture = Image7.Picture Or Image13.Picture = Image9.Picture Then
bien = bien + 1
Else
Image13.Picture = Nothing

End If

If Image14.Picture = Image2.Picture Or Image14.Picture = Image8.Picture Or Image14.Picture = Image10.Picture Then
bien = bien + 1
Else
Image14.Picture = Nothing

End If

If Image15.Picture = Image2.Picture Or Image15.Picture = Image8.Picture Or Image15.Picture = Image10.Picture Then
bien = bien + 1
Else
Image15.Picture = Nothing

End If

If Image16.Picture = Image2.Picture Or Image16.Picture = Image8.Picture Or Image16.Picture = Image10.Picture Then
bien = bien + 1
Else
Image16.Picture = Nothing

End If

If bien = 6 Then
Label25 = "Correcto"
bien = 0
Else
Label25 = "Incorrecto"
bien = 0
End If
End Sub


Private Sub Label2_Click()
Form7.Show
Form8.Hide

End Sub

Private Sub Label3_Click()
End
End Sub
