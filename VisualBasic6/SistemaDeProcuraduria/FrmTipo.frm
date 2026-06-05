VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmTipo 
   Caption         =   "Parametros"
   ClientHeight    =   885
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7710
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmTipo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   885
   ScaleWidth      =   7710
   StartUpPosition =   2  'CenterScreen
   Begin SIPROCURA.cCbo cbo 
      Height          =   510
      Left            =   0
      TabIndex        =   1
      Top             =   360
      Width           =   5910
      _ExtentX        =   10425
      _ExtentY        =   900
      BackColor       =   16777215
      ForeColor       =   0
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   5940
      TabIndex        =   0
      Top             =   45
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "acepta"
            Object.ToolTipText     =   "Aceptar"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Escoja Sesión"
      Height          =   285
      Left            =   45
      TabIndex        =   2
      Top             =   45
      Width           =   2085
   End
End
Attribute VB_Name = "FrmTipo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ObjFunciones As ClsFunciones
Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "acepta"
        Aceptar
    Case "sale":
        End
        Set FrmTipo = Nothing
    End Select
End Sub

Private Sub Cbo_KeyDown(KeyCode As Integer)
    If KeyCode = 13 Then
        Aceptar
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub
Private Sub Form_Load()
    Set ObjFunciones = New ClsFunciones
    ObjFunciones.QuitarMenuFormulario (Me.hwnd)
    Set ObjFunciones = Nothing
    cbo.EjecutaConsulta comboTipoPrograma
    cbo.Ancho 420
    cbo.Codigo = 0
    Barra.ImageList = FrmDibujos.Image48
    Barra.Buttons("sale").Image = "sale"
    Barra.Buttons("acepta").Image = "acepto"
End Sub
Private Sub Aceptar()
    If cbo.Codigo > 0 Then
        tDefecto.CodigoTipoPrograma = cbo.Codigo
        FrmExpediente.Show
        Unload Me
        Set FrmTipo = Nothing
    Else
        MsgBox ("Por favor escoja una opcion")
    End If
End Sub

