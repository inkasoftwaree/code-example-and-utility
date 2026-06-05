VERSION 5.00
Begin VB.UserControl uPlantillaEscrito 
   BackColor       =   &H00000000&
   ClientHeight    =   1590
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11340
   ScaleHeight     =   1590
   ScaleWidth      =   11340
   Begin VB.TextBox TxtObservacion 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   780
      Left            =   4860
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   0
      Width           =   6090
   End
   Begin VB.TextBox txtGenerado 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   690
      Left            =   4860
      Locked          =   -1  'True
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   780
      Width           =   6090
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Fecha ingreso :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   0
      TabIndex        =   10
      Top             =   270
      Width           =   975
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Documento     :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   0
      TabIndex        =   9
      Top             =   540
      Width           =   975
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Recurrente      :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   0
      TabIndex        =   8
      Top             =   810
      Width           =   990
   End
   Begin VB.Label LblEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Escrito"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FF80&
      Height          =   270
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   765
   End
   Begin VB.Label lblEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Estado"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   1080
      TabIndex        =   6
      ToolTipText     =   "Estado del Escrito"
      Top             =   0
      Width           =   2640
   End
   Begin VB.Label lblFechaIngreso 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Fecha de Ingreso"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   1080
      TabIndex        =   5
      Top             =   270
      Width           =   1425
   End
   Begin VB.Label lblDocumento 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Tipo Documento"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   1080
      TabIndex        =   4
      Top             =   540
      Width           =   1380
   End
   Begin VB.Label lblRecurrente 
      BackColor       =   &H00000000&
      Caption         =   "Recurrente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   1080
      TabIndex        =   3
      Top             =   810
      Width           =   3645
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Left            =   450
      TabIndex        =   2
      Top             =   1200
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Image imgVer 
      Height          =   240
      Left            =   4500
      MouseIcon       =   "uescrio.ctx":0000
      MousePointer    =   99  'Custom
      Picture         =   "uescrio.ctx":0CCA
      Top             =   90
      Width           =   240
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   0
      X2              =   11340
      Y1              =   1450
      Y2              =   1450
   End
End
Attribute VB_Name = "uPlantillaEscrito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Type tEscrito_
    Codigo As Integer
    Escrito As String
    Documento As String 'Tipo y numero
    Recurrente As String ' Recurrente y cargo
    FechaIngreso As String
    Estado As String
    IDTiene As Integer
    Observacion As String
End Type
Private tEscrito() As tEscrito_


Public Modificado As Boolean
Private bolAsignado As Boolean
Event Click()
Public Property Get Codigo() As Integer
    Codigo = lblCodigo.Caption
End Property

Public Property Let Codigo(ByVal strValor As Integer)
    lblCodigo.Caption = strValor
End Property

Public Property Get Escrito() As String
    Escrito = LblEscrito.Caption
End Property

Public Property Let Escrito(ByVal strValor As String)
    LblEscrito.Caption = strValor
End Property

Public Property Get Estado() As String
    Estado = lblEstado.Caption
End Property
Public Property Let Estado(ByVal strValor As String)
    lblEstado.Caption = strValor
End Property

Public Property Get FechaIngreso() As String
    Estado = lblFechaIngreso.Caption
End Property
Public Property Let FechaIngreso(ByVal strValor As String)
    lblFechaIngreso.Caption = strValor
End Property

Public Property Get Recurrente() As String
    Recurrente = lblRecurrente.Caption
End Property

Public Property Let Recurrente(ByVal strValor As String)
    lblRecurrente.Caption = strValor
End Property


Public Property Get Documento() As String
    Documento = lblDocumento.Caption
End Property

Public Property Let Documento(ByVal strValor As String)
    lblDocumento.Caption = strValor
End Property

Public Property Get Observacion() As String
    Observacion = TxtObservacion.Text
End Property

Public Property Let Observacion(ByVal strValor As String)
    TxtObservacion.Text = strValor
End Property

Private Sub Image1_Click()
    
End Sub

Private Sub imgVer_Click()
    RaiseEvent Click
End Sub

Private Sub lblEscrito_Change()
    PropertyChanged "Escrito"
End Sub

Private Sub lblEstado_Click()
    PropertyChanged "Estado"
End Sub

Private Sub TxtObservacion_Change()
    Modificado = True
End Sub

Private Sub UserControl_Initialize()
    Modificado = False
    bolAsignado = True
End Sub

Private Sub UserControl_Resize()
    UserControl.Height = 1485 + 20
    TxtObservacion.Move 4860, 0, UserControl.Width - 4860
    txtGenerado.Move 4860, 690, UserControl.Width - 4860
End Sub

Public Property Let Asignado(ByVal strValor As Boolean)
    bolAsignado = strValor
End Property

Public Property Get Asignado() As Boolean
    Asignado = bolAsignado
End Property

Public Property Get Desabilitado() As Boolean
    Desabilitado = UserControl.Enabled
End Property

Public Property Let Desabilitado(ByVal strValor As Boolean)
    UserControl.Enabled = strValor
End Property




