VERSION 5.00
Begin VB.Form Form7 
   BackColor       =   &H00800000&
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9510
   ControlBox      =   0   'False
   LinkTopic       =   "Form7"
   ScaleHeight     =   7110
   ScaleWidth      =   9510
   StartUpPosition =   3  'Windows Default
   Begin VB.Label Label27 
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
      Left            =   5760
      MouseIcon       =   "Comparacion.frx":0000
      MousePointer    =   99  'Custom
      TabIndex        =   26
      Top             =   6480
      Width           =   1692
   End
   Begin VB.Label Label26 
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
      Left            =   1320
      MouseIcon       =   "Comparacion.frx":030A
      MousePointer    =   99  'Custom
      TabIndex        =   25
      Top             =   6480
      Width           =   1692
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   1800
      TabIndex        =   24
      Top             =   2400
      Width           =   1932
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "sedentario"
      DragIcon        =   "Comparacion.frx":0614
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7200
      TabIndex        =   23
      Top             =   1440
      Width           =   1416
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   3960
      TabIndex        =   22
      Top             =   2400
      Width           =   1932
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   1800
      TabIndex        =   21
      Top             =   3120
      Width           =   1932
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   3960
      TabIndex        =   20
      Top             =   3120
      Width           =   1932
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   1800
      TabIndex        =   19
      Top             =   3840
      Width           =   1932
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   3960
      TabIndex        =   18
      Top             =   3840
      Width           =   1932
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   1800
      TabIndex        =   17
      Top             =   4560
      Width           =   1932
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   492
      Left            =   3960
      TabIndex        =   16
      Top             =   4560
      Width           =   1932
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "piedra"
      DragIcon        =   "Comparacion.frx":0A56
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7440
      TabIndex        =   15
      Top             =   1920
      Width           =   876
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
      Left            =   3120
      TabIndex        =   14
      Top             =   5520
      Width           =   1452
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "nómade"
      DragIcon        =   "Comparacion.frx":0E98
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7320
      TabIndex        =   13
      Top             =   2400
      Width           =   1104
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "caza y pesca"
      DragIcon        =   "Comparacion.frx":12DA
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7080
      TabIndex        =   12
      Top             =   3360
      Width           =   1692
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "aldea y ciudad"
      DragIcon        =   "Comparacion.frx":171C
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   6960
      TabIndex        =   11
      Top             =   2880
      Width           =   1908
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "agricultura"
      DragIcon        =   "Comparacion.frx":1B5E
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7200
      TabIndex        =   10
      Top             =   3840
      Width           =   1392
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "horda"
      DragIcon        =   "Comparacion.frx":1FA0
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7560
      TabIndex        =   9
      Top             =   4320
      Width           =   792
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "piedra y metal"
      DragIcon        =   "Comparacion.frx":23E2
      DragMode        =   1  'Automatic
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   396
      Left            =   7080
      TabIndex        =   8
      Top             =   4800
      Width           =   1860
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Arrastrá y soltá sobre el cuadro comparativo la palabra indicada, en el lugar apropiado. Cuando termines, hacé Click en corregir."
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
      Height          =   852
      Left            =   6600
      TabIndex        =   7
      Top             =   360
      Width           =   2892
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
      Left            =   1800
      TabIndex        =   6
      Top             =   1560
      Width           =   1932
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
      Left            =   3960
      TabIndex        =   5
      Top             =   1560
      Width           =   1932
   End
   Begin VB.Label Label21 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Patrón de Asentamiento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   492
      Left            =   120
      TabIndex        =   4
      Top             =   2400
      Width           =   1572
   End
   Begin VB.Label Label22 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Organización Social"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   492
      Left            =   0
      TabIndex        =   3
      Top             =   3120
      Width           =   1572
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Estructura Económica"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   492
      Left            =   0
      TabIndex        =   2
      Top             =   3840
      Width           =   1572
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Técnicas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   492
      Left            =   0
      TabIndex        =   1
      Top             =   4560
      Width           =   1572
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
      Left            =   7080
      TabIndex        =   0
      Top             =   5520
      Width           =   1812
   End
   Begin VB.Image Image2 
      Height          =   705
      Left            =   1920
      Picture         =   "Comparacion.frx":2824
      Top             =   360
      Width           =   4245
   End
End
Attribute VB_Name = "Form7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim contar As Integer









Private Sub Label1_DragDrop(Source As Control, X As Single, Y As Single)
Label1.Caption = Source
End Sub

Private Sub Label11_Click()
If Label1.Caption = "nómade" Then
Label1.ForeColor = vbWhite
contar = contar + 1
Else
Label1.ForeColor = vbRed
End If
If Label3.Caption = "sedentario" Then
Label3.ForeColor = vbWhite
contar = contar + 1
Else
Label3.ForeColor = vbRed
End If
If Label4.Caption = "horda" Then
Label4.ForeColor = vbWhite
contar = contar + 1
Else
Label4.ForeColor = vbRed
End If
If Label5.Caption = "aldea y ciudad" Then
Label5.ForeColor = vbWhite
contar = contar + 1
Else
Label5.ForeColor = vbRed
End If

If Label6.Caption = "caza y pesca" Then
Label6.ForeColor = vbWhite
contar = contar + 1
Else
Label6.ForeColor = vbRed
End If

If Label7.Caption = "agricultura" Then
Label7.ForeColor = vbWhite
contar = contar + 1
Else
Label7.ForeColor = vbRed
End If
If Label8.Caption = "piedra" Then
Label8.ForeColor = vbWhite
contar = contar + 1
Else
Label8.ForeColor = vbRed
End If

If Label9.Caption = "piedra y metal" Then
Label9.ForeColor = vbWhite
contar = contar + 1
Else
Label9.ForeColor = vbRed
End If
If contar = 8 Then
Label25.Caption = "Correcto"
contar = 0
Else
Label25.Caption = "Incorrecto"
contar = 0
End If
End Sub

Private Sub Label3_DragDrop(Source As Control, X As Single, Y As Single)
Label3.Caption = Source
End Sub

Private Sub Label4_DragDrop(Source As Control, X As Single, Y As Single)
Label4.Caption = Source
End Sub

Private Sub Label5_DragDrop(Source As Control, X As Single, Y As Single)
Label5.Caption = Source
End Sub

Private Sub Label6_DragDrop(Source As Control, X As Single, Y As Single)
Label6.Caption = Source
End Sub

Private Sub Label7_DragDrop(Source As Control, X As Single, Y As Single)
Label7.Caption = Source
End Sub

Private Sub Label8_DragDrop(Source As Control, X As Single, Y As Single)
Label8.Caption = Source
End Sub

Private Sub Label9_DragDrop(Source As Control, X As Single, Y As Single)
Label9.Caption = Source

End Sub


Private Sub Label26_Click()
End
End Sub

