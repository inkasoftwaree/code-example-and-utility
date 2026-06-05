VERSION 5.00
Begin VB.Form Form5 
   BackColor       =   &H00800080&
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9510
   ControlBox      =   0   'False
   LinkTopic       =   "Form5"
   ScaleHeight     =   7110
   ScaleWidth      =   9510
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   1200
      Top             =   2640
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Imprimir"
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
      Height          =   492
      Left            =   5040
      MouseIcon       =   "Red.frx":0000
      MousePointer    =   99  'Custom
      TabIndex        =   16
      Top             =   6600
      Width           =   1692
   End
   Begin VB.Label Label4 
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
      Left            =   7320
      MouseIcon       =   "Red.frx":030A
      MousePointer    =   99  'Custom
      TabIndex        =   15
      Top             =   6600
      Width           =   1692
   End
   Begin VB.Label Label1 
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
      Left            =   2880
      MouseIcon       =   "Red.frx":0614
      MousePointer    =   99  'Custom
      TabIndex        =   14
      Top             =   6600
      Width           =   1692
   End
   Begin VB.Label Label6 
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
      MouseIcon       =   "Red.frx":091E
      MousePointer    =   99  'Custom
      TabIndex        =   13
      Top             =   6600
      Width           =   1692
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "2.000.a. c."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   6720
      TabIndex        =   12
      Top             =   264
      Visible         =   0   'False
      Width           =   1284
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "    Neolítico"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   456
      Left            =   3720
      TabIndex        =   11
      Top             =   2400
      Visible         =   0   'False
      Width           =   2076
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agricultura"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   16.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   384
      Left            =   960
      TabIndex        =   10
      Top             =   3720
      Visible         =   0   'False
      Width           =   1704
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "  Ciudades"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   16.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   384
      Left            =   960
      TabIndex        =   9
      Top             =   5160
      Visible         =   0   'False
      Width           =   1620
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sedentaria"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   16.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   384
      Left            =   1080
      TabIndex        =   8
      Top             =   4440
      Visible         =   0   'False
      Width           =   1644
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "  Estados"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   16.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   384
      Left            =   1080
      TabIndex        =   7
      Top             =   5880
      Visible         =   0   'False
      Width           =   1440
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   3360
      X2              =   3360
      Y1              =   3840
      Y2              =   6120
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   2880
      X2              =   3360
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   2880
      X2              =   3360
      Y1              =   6120
      Y2              =   6120
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   2880
      X2              =   3360
      Y1              =   4680
      Y2              =   4680
   End
   Begin VB.Line Line5 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   2880
      X2              =   3360
      Y1              =   5400
      Y2              =   5400
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cercano Oriente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   1080
      TabIndex        =   6
      Top             =   1200
      Visible         =   0   'False
      Width           =   2136
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "América"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   6840
      TabIndex        =   5
      Top             =   1200
      Visible         =   0   'False
      Width           =   1080
   End
   Begin VB.Line Line6 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   3360
      X2              =   6360
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "7.000 a. c."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   1440
      TabIndex        =   4
      Top             =   276
      Visible         =   0   'False
      Width           =   1284
   End
   Begin VB.Line Line7 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   2160
      X2              =   2160
      Y1              =   1080
      Y2              =   720
   End
   Begin VB.Line Line8 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   7440
      X2              =   7440
      Y1              =   1080
      Y2              =   720
   End
   Begin VB.Label Label23 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "América"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   6960
      TabIndex        =   3
      Top             =   5664
      Visible         =   0   'False
      Width           =   1080
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Egipto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   6960
      TabIndex        =   2
      Top             =   4944
      Visible         =   0   'False
      Width           =   852
   End
   Begin VB.Label Label25 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mesopotamia"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   312
      Left            =   6600
      TabIndex        =   1
      Top             =   4224
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.Label Label26 
      BackStyle       =   0  'Transparent
      Caption         =   "Primeras Civilizaciones"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   468
      Left            =   4560
      TabIndex        =   0
      Top             =   4920
      Visible         =   0   'False
      Width           =   1452
   End
   Begin VB.Line Line9 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   5040
      X2              =   5040
      Y1              =   3480
      Y2              =   4920
   End
   Begin VB.Line Line10 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   6360
      X2              =   6360
      Y1              =   4200
      Y2              =   5880
   End
   Begin VB.Line Line11 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   6360
      X2              =   6480
      Y1              =   4200
      Y2              =   4200
   End
   Begin VB.Line Line12 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   6240
      X2              =   6480
      Y1              =   5160
      Y2              =   5160
   End
   Begin VB.Line Line13 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   6360
      X2              =   6480
      Y1              =   5880
      Y2              =   5880
   End
   Begin VB.Line Line14 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   4320
      X2              =   3360
      Y1              =   5160
      Y2              =   5160
   End
   Begin VB.Line Line15 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Visible         =   0   'False
      X1              =   4920
      X2              =   4920
      Y1              =   1440
      Y2              =   1920
   End
   Begin VB.Shape Shape8 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   960
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Visible         =   0   'False
      Width           =   2412
   End
   Begin VB.Shape Shape6 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   960
      Shape           =   4  'Rounded Rectangle
      Top             =   1080
      Visible         =   0   'False
      Width           =   2412
   End
   Begin VB.Shape Shape2 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   840
      Shape           =   4  'Rounded Rectangle
      Top             =   3600
      Visible         =   0   'False
      Width           =   2052
   End
   Begin VB.Shape Shape4 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   840
      Shape           =   4  'Rounded Rectangle
      Top             =   4320
      Visible         =   0   'False
      Width           =   2052
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H00C0C000&
      FillStyle       =   0  'Solid
      Height          =   1572
      Left            =   3600
      Shape           =   2  'Oval
      Top             =   1920
      Visible         =   0   'False
      Width           =   2652
   End
   Begin VB.Shape Shape3 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   840
      Shape           =   4  'Rounded Rectangle
      Top             =   5040
      Visible         =   0   'False
      Width           =   2052
   End
   Begin VB.Shape Shape5 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   840
      Shape           =   4  'Rounded Rectangle
      Top             =   5760
      Visible         =   0   'False
      Width           =   2052
   End
   Begin VB.Shape Shape13 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   492
      Left            =   4320
      Shape           =   4  'Rounded Rectangle
      Top             =   4920
      Visible         =   0   'False
      Width           =   1932
   End
   Begin VB.Shape Shape10 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   6480
      Shape           =   4  'Rounded Rectangle
      Top             =   4080
      Visible         =   0   'False
      Width           =   1932
   End
   Begin VB.Shape Shape11 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   6480
      Shape           =   4  'Rounded Rectangle
      Top             =   4800
      Visible         =   0   'False
      Width           =   1932
   End
   Begin VB.Shape Shape12 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   6480
      Shape           =   4  'Rounded Rectangle
      Top             =   5520
      Visible         =   0   'False
      Width           =   1932
   End
   Begin VB.Shape Shape9 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   6360
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Visible         =   0   'False
      Width           =   1932
   End
   Begin VB.Shape Shape7 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   612
      Left            =   6360
      Shape           =   4  'Rounded Rectangle
      Top             =   1080
      Visible         =   0   'False
      Width           =   1932
   End
End
Attribute VB_Name = "Form5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim a As Integer


Private Sub Label4_Click()
Form6.Show
Form5.Hide
End Sub

Private Sub Label6_Click()
End
End Sub

Private Sub Label8_Click()
Form5.PrintForm
End Sub

Private Sub Timer1_Timer()
If a = 1 Then
Shape1.Visible = True
ElseIf a = 2 Then
Label2.Visible = True
ElseIf a = 3 Then
Label1.Visible = True
ElseIf a = 4 Then
Shape8.Visible = True
ElseIf a = 5 Then
Label15.Visible = True


ElseIf a = 7 Then
Shape6.Visible = True
ElseIf a = 8 Then
Label11.Visible = True

ElseIf a = 10 Then
Shape9.Visible = True
ElseIf a = 11 Then
Label17.Visible = True

ElseIf a = 13 Then
Shape7.Visible = True
ElseIf a = 14 Then
Label13.Visible = True

ElseIf a = 16 Then
Line7.Visible = True
Line8.Visible = True
ElseIf a = 17 Then
Line6.Visible = True
ElseIf a = 18 Then
Line15.Visible = True
ElseIf a = 19 Then
Shape13.Visible = True
ElseIf a = 20 Then
Label26.Visible = True
ElseIf a = 21 Then
Shape2.Visible = True
ElseIf a = 22 Then
Label3.Visible = True
ElseIf a = 23 Then
Label4.Visible = True
ElseIf a = 24 Then
Shape4.Visible = True
ElseIf a = 25 Then
Label7.Visible = True
ElseIf a = 26 Then
Label8.Visible = True
ElseIf a = 27 Then
Shape3.Visible = True
ElseIf a = 28 Then
Label5.Visible = True
ElseIf a = 29 Then
Label6.Visible = True
ElseIf a = 30 Then
Shape5.Visible = True
ElseIf a = 31 Then
Label9.Visible = True


ElseIf a = 33 Then
Line14.Visible = True
ElseIf a = 34 Then
Line1.Visible = True
ElseIf a = 35 Then
Line2.Visible = True
ElseIf a = 36 Then
Line4.Visible = True
ElseIf a = 37 Then
Line5.Visible = True
ElseIf a = 38 Then
Line3.Visible = True
ElseIf a = 39 Then
Shape10.Visible = True
ElseIf a = 40 Then
Label25.Visible = True

ElseIf a = 42 Then
Shape11.Visible = True
ElseIf a = 43 Then
Label24.Visible = True

ElseIf a = 45 Then
Shape12.Visible = True
ElseIf a = 46 Then
Label23.Visible = True

ElseIf a = 48 Then
Line10.Visible = True
ElseIf a = 49 Then
Line11.Visible = True
ElseIf a = 50 Then
Line12.Visible = True
ElseIf a = 51 Then
Line13.Visible = True
ElseIf a = 52 Then
Line9.Visible = True
End If
a = a + 1
End Sub
