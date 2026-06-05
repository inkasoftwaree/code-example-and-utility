VERSION 5.00
Begin VB.Form frmMensaje 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mensaje"
   ClientHeight    =   3225
   ClientLeft      =   45
   ClientTop       =   8460
   ClientWidth     =   4740
   Icon            =   "Form_mensajeitor.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   4740
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAcepta 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   3015
      Picture         =   "Form_mensajeitor.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   5
      Tag             =   "Graba"
      ToolTipText     =   "Aceptar"
      Top             =   1980
      Width           =   750
   End
   Begin VB.CommandButton cmdSale 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   3840
      Picture         =   "Form_mensajeitor.frx":1CD6
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir"
      Top             =   1980
      Width           =   800
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   855
      Left            =   45
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   990
      Width           =   4590
   End
   Begin Documento.cCbo cboUsuario 
      Height          =   390
      Left            =   45
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   360
      Width           =   4620
      _ExtentX        =   8149
      _ExtentY        =   688
      TamañoFuente    =   9.75
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Enviar a"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   45
      TabIndex        =   3
      Top             =   45
      Width           =   795
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      Caption         =   "Mensaje:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   45
      TabIndex        =   1
      Top             =   720
      Width           =   975
   End
End
Attribute VB_Name = "frmMensaje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim topping, leftping As Integer
Private Declare Function NetMessageBufferSend Lib "netapi32.dll" (ByVal servername As String, ByVal msgname As String, ByVal fromname As String, ByVal Buffer As String, ByVal BufSize As Long) As Long

Private Sub cmdAcepta_Click()
    
    Dim ret As Long
    
    If Trim$(cboUsuario.Dato1) = "" Then
        MsgBox ("El cuadro del nombre está vacio")
        Exit Sub
    End If
    
    If Text2.Text = "" Then
        MsgBox ("El cuadro del mensaje está vacio")
        Exit Sub
    End If
    
    ret = NetSendMessage(Trim$(cboUsuario.Dato1), Text2.Text)
    If ret <> 0 Then
        MsgBox ("El mensaje no pudo enviarse")
    End If
    
End Sub

Private Sub cmdSale_Click()
    Unload Me
    Set frmMensaje = Nothing
End Sub

Private Sub Form_Load()
    cboUsuario.EjecutaConsulta comboUsuarioParaMensaje
    cboUsuario.Ancho 250
End Sub

Private Function NetSendMessage(ByVal sSendTo As String, ByVal sMessage As String) As Long
    Dim ret As Long
    
    sSendTo = StrConv(sSendTo, vbUnicode)
    sMessage = StrConv(sMessage, vbUnicode)
    
    NetSendMessage = NetMessageBufferSend(vbNullString, sSendTo, vbNullString, _
    sMessage, Len(sMessage))
End Function

