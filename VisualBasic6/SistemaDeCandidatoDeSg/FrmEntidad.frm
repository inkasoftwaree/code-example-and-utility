VERSION 5.00
Begin VB.Form FrmEntidad 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Datos de la Entidad"
   ClientHeight    =   5235
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7485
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
   Picture         =   "FrmEntidad.frx":156E
   ScaleHeight     =   5235
   ScaleWidth      =   7485
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtRutaImagen 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   90
      Locked          =   -1  'True
      MaxLength       =   200
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   3780
      Width           =   7260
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
      Height          =   930
      Left            =   90
      TabIndex        =   22
      Top             =   4230
      Width           =   2505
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
         Height          =   800
         Left            =   75
         Picture         =   "FrmEntidad.frx":3B88
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Grabar Orden de Pedido"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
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
         Height          =   800
         Left            =   1875
         Picture         =   "FrmEntidad.frx":4DEA
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   1275
         Picture         =   "FrmEntidad.frx":5AB4
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   550
      End
      Begin VB.CommandButton CmdEditar 
         Appearance      =   0  'Flat
         Caption         =   "E&dita"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   675
         Picture         =   "FrmEntidad.frx":6D16
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Editar Registro"
         Top             =   75
         Width           =   550
      End
   End
   Begin VB.TextBox TxtArea 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   2085
      Locked          =   -1  'True
      MaxLength       =   150
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   840
      Width           =   5325
   End
   Begin VB.TextBox TxtRUC 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   75
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   7
      Tag             =   "Dato"
      Text            =   "12345678901"
      Top             =   2025
      Width           =   1700
   End
   Begin VB.TextBox TxtTelefono1 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   1950
      Locked          =   -1  'True
      MaxLength       =   10
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   2025
      Width           =   1700
   End
   Begin VB.TextBox TxtDireccion 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   2070
      Locked          =   -1  'True
      MaxLength       =   250
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   1320
      Width           =   5325
   End
   Begin VB.TextBox TxtRazon 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   900
      Locked          =   -1  'True
      MaxLength       =   200
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   360
      Width           =   6495
   End
   Begin VB.TextBox TxtTelefono2 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   3825
      Locked          =   -1  'True
      MaxLength       =   10
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   2025
      Width           =   1700
   End
   Begin VB.TextBox TxtFax 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   5700
      Locked          =   -1  'True
      MaxLength       =   10
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   2025
      Width           =   1700
   End
   Begin VB.TextBox TxtEmail 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   1050
      Locked          =   -1  'True
      MaxLength       =   150
      TabIndex        =   15
      Tag             =   "Dato"
      Top             =   2490
      Width           =   6360
   End
   Begin VB.TextBox TxtWeb 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   1050
      Locked          =   -1  'True
      MaxLength       =   200
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   3015
      Width           =   6360
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ubicacion de Imagenes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   90
      TabIndex        =   24
      Tag             =   "No"
      Top             =   3510
      Width           =   2280
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Area de la Entidad"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   2
      Tag             =   "No"
      Top             =   975
      Width           =   1815
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Web"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   16
      Tag             =   "No"
      Top             =   3090
      Width           =   435
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre Entidad"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   900
      TabIndex        =   0
      Tag             =   "No"
      Top             =   75
      Width           =   1545
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Direccion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   4
      Tag             =   "No"
      Top             =   1500
      Width           =   900
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono 1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1950
      TabIndex        =   8
      Tag             =   "No"
      Top             =   1785
      Width           =   1050
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "RUC"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   6
      Tag             =   "No"
      Top             =   1785
      Width           =   390
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono 2"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3825
      TabIndex        =   10
      Tag             =   "No"
      Top             =   1770
      Width           =   1050
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fax"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5700
      TabIndex        =   12
      Tag             =   "No"
      Top             =   1770
      Width           =   345
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E-m@il"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   14
      Tag             =   "No"
      Top             =   2640
      Width           =   675
   End
End
Attribute VB_Name = "FrmEntidad"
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
Private RUC As String, EMAIL As String, WEB As String, DETALLE As String
Private idproceso As Double, AREA As String, RUTAIMAGEN As String
Private Sub CmdEditar_Click()
  Call PObj(Me, False, True)

  CmdEditar.Enabled = False
  CmdGrabar.Enabled = True
  CmdRevertir.Enabled = True
  TxtRazon.SetFocus
End Sub

Private Sub CmdGrabar_Click()

 
  Call Variables
    
  sSql = "DELETE FROM Entidad"
  Cmd.CommandText = sSql: Cmd.Execute
  
  sSql = "INSERT INTO Entidad (NOMBRE, area, DIRECCION, TELEFONO1, TELEFONO2, " & _
  "FAX, EMAIL, WEB, RUC, idproceso, rutaimagen) " & _
  "VALUES('?','?','?','?','?','?','?','?','?','?','?') "
  Cmd.CommandText = SQLParams(sSql, NOMBRE, AREA, DIRECCION, TELEFONO1, _
                    TELEFONO2, FAX, EMAIL, WEB, RUC, idproceso, RUTAIMAGEN)
  Cmd.Execute
  Call PObj(Me, False, False)
  Call BasInicio.PProceso
  CmdEditar.Enabled = Not False
  CmdGrabar.Enabled = Not True
  CmdRevertir.Enabled = Not True
  Grabar = 0
End Sub

Private Sub CmdRevertir_Click()
   Call PObj(Me, False, False)
   CmdEditar.Enabled = Not False
  CmdGrabar.Enabled = Not True
  CmdRevertir.Enabled = Not True
End Sub
Private Sub CmdSalir_Click()
   Unload Me
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
  Call PObj(Me, True, False)
  CmdEditar.Enabled = True
  CmdGrabar.Enabled = False
  CmdRevertir.Enabled = False
  CmdSalir.Enabled = True
  
  If Rs1.State = adStateOpen Then Rs1.Close
  sSql = "SELECT Entidad.nombre AS nombre, area, direccion, ruc, telefono1, " & _
  "telefono2, fax, email, web, Entidad.idproceso AS idproceso, TipoProceso.nombre AS proceso, Entidad.rutaimagen AS rutaimagen  " & _
  "FROM Entidad LEFT JOIN TipoProceso ON Entidad.idproceso = TipoProceso.codigo"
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
  TxtRutaImagen.Text = "" & Rs1!RUTAIMAGEN


  Rs1.Close
  Grabar = 0
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If Grabar = 1 Or Grabar = 2 Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        CmdGrabar_Click
       ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
     End If
  End If
  
End Sub







Private Sub TxtDireccion_GotFocus()
Call SeleccionarTexto
End Sub
Private Sub txtemail_GotFocus()
Call SeleccionarTexto
End Sub
Private Sub txtfax_GotFocus()
Call SeleccionarTexto
End Sub

Private Sub TxtRazon_GotFocus()
Call SeleccionarTexto
End Sub
Private Sub txtruc_GotFocus()
Call SeleccionarTexto
End Sub

Private Sub TxtTelefono1_GotFocus()
Call SeleccionarTexto
End Sub
Private Sub TxtTelefono2_GotFocus()
Call SeleccionarTexto
End Sub
Private Sub TxtWeb_GotFocus()
Call SeleccionarTexto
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
    RUTAIMAGEN = Trim(TxtRutaImagen.Text)
End Sub
