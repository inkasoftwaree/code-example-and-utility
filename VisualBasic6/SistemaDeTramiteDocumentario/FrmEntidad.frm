VERSION 5.00
Begin VB.Form FrmConfiguracion 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuración"
   ClientHeight    =   5190
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7365
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmEntidad.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   7365
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraConfiguracion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3795
      Left            =   60
      TabIndex        =   24
      Top             =   0
      Visible         =   0   'False
      Width           =   7035
      Begin VB.TextBox Txtsmtp 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   0
         MaxLength       =   200
         TabIndex        =   25
         Tag             =   "Dato"
         Top             =   300
         Width           =   2355
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SMTP"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   0
         TabIndex        =   26
         Tag             =   "No"
         Top             =   60
         Width           =   495
      End
   End
   Begin VB.Frame FraEntidad 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3795
      Left            =   60
      TabIndex        =   5
      Top             =   0
      Width           =   7035
      Begin VB.TextBox TxtWeb 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   975
         MaxLength       =   200
         TabIndex        =   14
         Tag             =   "Dato"
         Top             =   3375
         Width           =   5985
      End
      Begin VB.TextBox TxtEmail 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   975
         MaxLength       =   150
         TabIndex        =   13
         Tag             =   "Dato"
         Top             =   2925
         Width           =   5985
      End
      Begin VB.TextBox TxtFax 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   5280
         MaxLength       =   10
         TabIndex        =   12
         Tag             =   "Dato"
         Top             =   2460
         Width           =   1700
      End
      Begin VB.TextBox TxtTelefono2 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   3525
         MaxLength       =   10
         TabIndex        =   11
         Tag             =   "Dato"
         Top             =   2460
         Width           =   1700
      End
      Begin VB.TextBox TxtRazon 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   0
         MaxLength       =   200
         TabIndex        =   10
         Tag             =   "Dato"
         Top             =   300
         Width           =   6975
      End
      Begin VB.TextBox TxtDireccion 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   0
         MaxLength       =   250
         TabIndex        =   9
         Tag             =   "Dato"
         Top             =   1635
         Width           =   6945
      End
      Begin VB.TextBox TxtTelefono1 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   8
         Tag             =   "Dato"
         Top             =   2460
         Width           =   1545
      End
      Begin VB.TextBox TxtRUC 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   0
         MaxLength       =   12
         TabIndex        =   7
         Tag             =   "Dato"
         Top             =   2460
         Width           =   1845
      End
      Begin VB.TextBox TxtArea 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   750
         MaxLength       =   150
         TabIndex        =   6
         Tag             =   "Dato"
         Top             =   810
         Width           =   6195
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "E-m@il"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   15
         TabIndex        =   23
         Tag             =   "No"
         Top             =   3030
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fax"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   5280
         TabIndex        =   22
         Tag             =   "No"
         Top             =   2085
         Width           =   405
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 2"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   3525
         TabIndex        =   21
         Tag             =   "No"
         Top             =   2100
         Width           =   1185
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RUC"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   0
         TabIndex        =   20
         Tag             =   "No"
         Top             =   2100
         Width           =   480
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 1"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   1875
         TabIndex        =   19
         Tag             =   "No"
         Top             =   2100
         Width           =   1185
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Direccion"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   0
         TabIndex        =   18
         Tag             =   "No"
         Top             =   1335
         Width           =   1005
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Organización"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   0
         TabIndex        =   17
         Tag             =   "No"
         Top             =   60
         Width           =   1230
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Web"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   0
         TabIndex        =   16
         Tag             =   "No"
         Top             =   3450
         Width           =   495
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area"
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   0
         TabIndex        =   15
         Tag             =   "No"
         Top             =   885
         Width           =   510
      End
   End
   Begin VB.OptionButton OptOpcion 
      BackColor       =   &H8000000A&
      Caption         =   "Configuración"
      Height          =   375
      Index           =   1
      Left            =   2100
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3840
      Width           =   2000
   End
   Begin VB.OptionButton OptOpcion 
      BackColor       =   &H8000000A&
      Caption         =   "Entidad"
      Height          =   375
      Index           =   0
      Left            =   60
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3840
      Value           =   -1  'True
      Width           =   2000
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   60
      TabIndex        =   0
      Top             =   4260
      Width           =   1365
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   720
         Picture         =   "FrmEntidad.frx":0ECA
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         Caption         =   "&Graba"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   75
         Picture         =   "FrmEntidad.frx":1794
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Grabar Orden de Pedido"
         Top             =   75
         Width           =   600
      End
   End
End
Attribute VB_Name = "FrmConfiguracion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'VARIABLES GLOBALES
Private Bandera As Integer
Private Criterio As String

'DATOS DE LA EMPRESA
Private NOMBRE As String, DIRECCION As String, TELEFONO1 As String, TELEFONO2 As String, FAX As String
Private RUC As String, EMAIL As String, WEB As String
Private AREA As String, FOTO As String * 1, SMTP As String
Private MODIFICADO As Boolean




Private Sub CmdGrabar_Click()

 
  Call Variables
    
  sSql = "DELETE FROM Entidad"
  Cmd.CommandText = sSql: Cmd.Execute
  
  sSql = "INSERT INTO Entidad (NOMBRE, area, DIRECCION, TELEFONO1, TELEFONO2, " & _
  "FAX, EMAIL, WEB, RUC, smtp) " & _
  "VALUES('?','?','?','?','?','?','?','?','?','?') "
  Cmd.CommandText = SQLParams(sSql, NOMBRE, AREA, DIRECCION, TELEFONO1, _
                    TELEFONO2, FAX, EMAIL, WEB, RUC, SMTP)
  Cmd.Execute
  Call BasInicio.PProceso



  MODIFICADO = False
End Sub

Private Sub CmdSalir_Click()
   Unload Me
End Sub





Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
 
  
  Call PObj(Me, True, True)
  CmdSalir.Enabled = True
  
  If Rs1.State = adStateOpen Then Rs1.Close
  sSql = "SELECT * FROM Entidad"
  Rs1.Source = sSql: Rs1.Open
  If Rs1.RecordCount = 0 Then Rs1.Close: Exit Sub
  TxtRazon.Text = "" & Rs1!NOMBRE
  TxtArea.Text = "" & Rs1!AREA
  TxtDireccion.Text = "" & Rs1!DIRECCION
  TxtTelefono1.Text = "" & Rs1!TELEFONO1
  TxtTelefono2.Text = "" & Rs1!TELEFONO2
  TxtFax.Text = "" & Rs1!FAX
  TxtEmail.Text = "" & Rs1!EMAIL
  TxtWeb.Text = "" & Rs1!WEB
  TxtRUC.Text = "" & Rs1!RUC
  Txtsmtp.Text = "" & Rs1!SMTP


  
  Rs1.Close
  MODIFICADO = False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If MODIFICADO = True Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        CmdGrabar_Click
       ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
     End If
  End If
  
End Sub





Private Sub OptOpcion_Click(Index As Integer)
If OptOpcion(0).Value = True Then
   FraEntidad.Visible = True
   FraConfiguracion.Visible = False
 ElseIf OptOpcion(1).Value = True Then
   FraEntidad.Visible = False
   FraConfiguracion.Visible = True
End If
End Sub

Private Sub TxtArea_Change()
MODIFICADO = True
End Sub

Private Sub TxtDireccion_Change()
MODIFICADO = True
End Sub



Private Sub TxtEmail_Change()
MODIFICADO = True
End Sub

Private Sub TxtFax_Change()
MODIFICADO = True
End Sub

Private Sub TxtRazon_Change()
MODIFICADO = True
End Sub



Private Sub TxtRUC_Change()
MODIFICADO = True
End Sub


Private Sub TxtTelefono1_Change()
MODIFICADO = True
End Sub



Private Sub TxtTelefono2_Change()
MODIFICADO = True
End Sub


Private Sub TxtWeb_Change()
  MODIFICADO = True
End Sub

Private Sub Variables()

    NOMBRE = Trim(TxtRazon.Text)
    AREA = Trim(TxtArea.Text)
    DIRECCION = Trim(TxtDireccion.Text)
    TELEFONO1 = Trim(TxtTelefono1.Text)
    TELEFONO2 = Trim(TxtTelefono2.Text)
    FAX = Trim(TxtFax.Text)
    EMAIL = Trim(TxtEmail.Text)
    WEB = Trim(TxtWeb.Text)
    RUC = Trim(TxtRUC.Text)
    SMTP = Trim(Txtsmtp.Text)
    
End Sub
