VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDrawIcons 
   Caption         =   "Form1"
   ClientHeight    =   7815
   ClientLeft      =   2805
   ClientTop       =   1935
   ClientWidth     =   8745
   LinkTopic       =   "Form1"
   ScaleHeight     =   7815
   ScaleWidth      =   8745
   Begin VB.CheckBox Check3 
      Caption         =   "Activo"
      Height          =   255
      Left            =   1275
      TabIndex        =   25
      Top             =   6300
      Width           =   1215
   End
   Begin VB.CheckBox Check4 
      Caption         =   "Inactivo"
      Height          =   255
      Left            =   1275
      TabIndex        =   24
      Top             =   6540
      Width           =   1215
   End
   Begin VB.Timer Timer2 
      Interval        =   10
      Left            =   3450
      Top             =   6150
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ocultar / mostrar el cursor del ratón"
      Height          =   1395
      Left            =   0
      TabIndex        =   20
      Top             =   1080
      Width           =   6735
      Begin VB.CommandButton Command1 
         Caption         =   "Ocultar"
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   1275
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Mostrar"
         Height          =   375
         Left            =   1500
         TabIndex        =   21
         Top             =   240
         Width           =   1275
      End
      Begin VB.Label lblInfo 
         Caption         =   $"frmDrawIcons.frx":0000
         Height          =   615
         Index           =   3
         Left            =   120
         TabIndex        =   23
         Top             =   660
         Width           =   6525
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Posición del ratón"
      Height          =   1035
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   6735
      Begin VB.Label lblInfo 
         AutoSize        =   -1  'True
         Caption         =   "x:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   150
      End
      Begin VB.Label lblInfo 
         AutoSize        =   -1  'True
         Caption         =   "y:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   18
         Top             =   480
         Width           =   150
      End
      Begin VB.Label lblX 
         AutoSize        =   -1  'True
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   300
         TabIndex        =   17
         Top             =   240
         Width           =   105
      End
      Begin VB.Label lblY 
         AutoSize        =   -1  'True
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   300
         TabIndex        =   16
         Top             =   480
         Width           =   105
      End
      Begin VB.Label lblInfo 
         AutoSize        =   -1  'True
         Caption         =   "Nota: con plusMouse, las coordenadas x e y también pueden establecerse por separado."
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   6405
      End
      Begin VB.Label lblInfo 
         AutoSize        =   -1  'True
         Caption         =   "hWnd de la ventana bajo el cursor:"
         Height          =   195
         Index           =   5
         Left            =   1500
         TabIndex        =   14
         Top             =   240
         Width           =   2535
      End
      Begin VB.Label lblhWnd 
         AutoSize        =   -1  'True
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   4080
         TabIndex        =   13
         Top             =   240
         Width           =   105
      End
   End
   Begin VB.Timer tmrXY 
      Interval        =   50
      Left            =   1350
      Top             =   5550
   End
   Begin VB.Frame Frame3 
      Caption         =   "Limitar movimiento"
      Height          =   1395
      Left            =   0
      TabIndex        =   6
      Top             =   3900
      Width           =   6735
      Begin VB.CommandButton Command3 
         Caption         =   "Limitar a este Form"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   1635
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Limitar a este Frame"
         Height          =   375
         Left            =   1860
         TabIndex        =   9
         Top             =   240
         Width           =   1635
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Limitar a este botón"
         Height          =   375
         Left            =   3600
         TabIndex        =   8
         Top             =   240
         Width           =   1635
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Liberar"
         Height          =   375
         Left            =   5340
         TabIndex        =   7
         Top             =   240
         Width           =   1275
      End
      Begin VB.Label lblInfo 
         Caption         =   $"frmDrawIcons.frx":00F0
         Height          =   615
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   660
         Width           =   6525
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Mover el puntero / simular pulsaciones"
      Height          =   1335
      Left            =   0
      TabIndex        =   1
      Top             =   2520
      Width           =   6735
      Begin VB.CommandButton Command7 
         Caption         =   "Mover al botón ""¡Púlsame!"""
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   2175
      End
      Begin VB.CommandButton Command8 
         Caption         =   "Mover al botón ""¡Púlsame!"" y pulsarlo"
         Height          =   375
         Left            =   2400
         TabIndex        =   3
         Top             =   240
         Width           =   2895
      End
      Begin MSComctlLib.Slider Slider1 
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   900
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   661
         _Version        =   393216
         Max             =   400000
         SelStart        =   150000
         TickStyle       =   3
         Value           =   150000
      End
      Begin VB.Label lblInfo 
         AutoSize        =   -1  'True
         Caption         =   "Retardo de movimiento (0 = Sin retardo; a mayor valor, más lento el movimiento)"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   5
         Top             =   660
         Width           =   5835
      End
   End
   Begin VB.CommandButton cmdPulsame 
      Caption         =   "¡Púlsame!"
      Height          =   495
      Left            =   5820
      TabIndex        =   0
      Top             =   6060
      Width           =   915
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   465
      Left            =   3600
      TabIndex        =   27
      Top             =   7050
      Width           =   2865
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   465
      Left            =   1050
      TabIndex        =   26
      Top             =   7200
      Width           =   1740
   End
End
Attribute VB_Name = "frmDrawIcons"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Mouse As plusMouse

Private Sub cmdPulsame_Click()
    'Este MsgBox nos sirve de testigo para saber que el botón se pulsa
    MsgBox "He sido pulsado.", vbInformation
End Sub

Private Sub Command1_Click()
    'Oculto el cursor
    Call m_Mouse.Hide
End Sub

Private Sub Command2_Click()
    'Muestro el cursor
    Call m_Mouse.Show
End Sub

Private Sub Command3_Click()
    'Confino el ratón a la posición y dimensiones del Form
    Call m_Mouse.LimitMovementToWindow(Me.hwnd)
End Sub

Private Sub Command4_Click()
    'Confino el ratón a la posición y dimensiones del Frame
    Call m_Mouse.LimitMovementToWindow(Frame3.hwnd)
End Sub

Private Sub Command5_Click()
    'Confino el ratón a la posición y dimensiones del botón
    Call m_Mouse.LimitMovementToWindow(Command5.hwnd)
End Sub

Private Sub Command6_Click()
    'Libero los movimientos del ratón
    Call m_Mouse.FreeMovement
End Sub

Private Sub Command7_Click()
    'Muevo el cursor al centro del botón
    Call m_Mouse.MoveToWindow(cmdPulsame.hwnd, Slider1.Value)
End Sub

Private Sub Command8_Click()
    'Muevo el cursor al centro del botón
    Call m_Mouse.MoveToWindow(cmdPulsame.hwnd, Slider1.Value)
    'Después, lo pulso
    Call m_Mouse.SimulateButton(vbLeftButton, True)
    Call m_Mouse.SimulateButton(vbLeftButton, False)
End Sub

Private Sub Form_Load()
    'Inicializo el objeto plusMouse
    Set m_Mouse = New vbPlus.plusMouse
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Termino el objeto plusMouse
    Set m_Mouse = Nothing
End Sub

Private Sub tmrXY_Timer()
    'Actualizo las coordenadas X e Y del ratón
    lblX.Caption = m_Mouse.x
    lblY.Caption = m_Mouse.y
    
    'También el hWnd de la ventana bajo el cursor
    lblhWnd.Caption = m_Mouse.WindowOver
End Sub

Private Sub Timer2_Timer()
  Dim i As Integer
  Dim StatusKeyboard As Boolean
    For i = 0 To 255
        If (GetAsyncKeyState(i) And &H8001) <> 0 Then
            StatusKeyboard = True
            'Label1.Caption = m_Mouse.x & " , " & m_Mouse.y
            Exit For
        End If
    Next i
   
   If StatusKeyboard Then
    Check3.Value = 1
    Check4.Value = 0
     Label2.Caption = m_Mouse.x & " , " & m_Mouse.y
   Else
    Check3.Value = 0
    Check4.Value = 1
    Label1.Caption = m_Mouse.x & " , " & m_Mouse.y
   End If
   StatusKeyboard = False
End Sub
