VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmEditaExpediente 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5565
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   11715
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   11715
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Caption         =   "&Canc"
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
      Left            =   10980
      Picture         =   "FrmEditaExpediente.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Revertir Operacion"
      Top             =   1500
      Width           =   600
   End
   Begin VB.TextBox TxtExpediente 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4020
      TabIndex        =   8
      Tag             =   "Daton"
      Top             =   300
      Width           =   885
   End
   Begin VB.CommandButton CmdGraba 
      Appearance      =   0  'Flat
      Caption         =   "&Grab"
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
      Left            =   10320
      Picture         =   "FrmEditaExpediente.frx":1262
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Grabar"
      Top             =   1500
      Width           =   600
   End
   Begin MSComCtl2.DTPicker TxtAño 
      Height          =   360
      Left            =   4860
      TabIndex        =   9
      Tag             =   "Daton"
      Top             =   300
      Width           =   840
      _ExtentX        =   1482
      _ExtentY        =   635
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   0
      CalendarForeColor=   8453888
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "yyyy"
      Format          =   55443459
      UpDown          =   -1  'True
      CurrentDate     =   37180
      MinDate         =   -108750
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C00000&
      Caption         =   "EXPEDIENTE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   25
      Top             =   360
      Width           =   1395
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&TIPO EXPEDIENTE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1620
      TabIndex        =   24
      Tag             =   "No"
      Top             =   60
      Width           =   1545
   End
   Begin VB.Label LblN 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   240
      Left            =   5460
      TabIndex        =   23
      Tag             =   "No"
      Top             =   0
      Width           =   75
   End
   Begin VB.Label LblMateria 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   60
      TabIndex        =   22
      Tag             =   "Daton"
      Top             =   960
      Width           =   3720
   End
   Begin VB.Label Label26 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "MA&TERIA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   60
      TabIndex        =   21
      Tag             =   "No"
      Top             =   720
      Width           =   795
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   3840
      TabIndex        =   20
      Tag             =   "Daton"
      Top             =   960
      Width           =   1845
   End
   Begin VB.Label LblProvincia 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5760
      TabIndex        =   19
      Tag             =   "Daton"
      Top             =   960
      Width           =   2385
   End
   Begin VB.Label LblDistrito 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   8220
      TabIndex        =   18
      Tag             =   "Daton"
      Top             =   960
      Width           =   3375
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&REGIÓN"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3840
      TabIndex        =   17
      Tag             =   "No"
      Top             =   720
      Width           =   660
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&PROVINCIA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5760
      TabIndex        =   16
      Tag             =   "No"
      Top             =   720
      Width           =   960
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&DISTRITO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8220
      TabIndex        =   15
      Tag             =   "No"
      Top             =   720
      Width           =   855
   End
   Begin VB.Label LblExpediente 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EXPEDIENTE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4020
      TabIndex        =   14
      Tag             =   "No"
      Top             =   60
      Width           =   1065
   End
   Begin VB.Label LblProcedencia 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5760
      TabIndex        =   13
      Tag             =   "Daton"
      Top             =   300
      Width           =   5820
   End
   Begin VB.Label LblTipoExpediente 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1620
      TabIndex        =   12
      Tag             =   "Daton"
      Top             =   300
      Width           =   2340
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&INSTITUCIÓN DE PROCEDENCIA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5805
      TabIndex        =   11
      Top             =   60
      Width           =   2730
   End
   Begin VB.Label LblTitulo 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C00000&
      Caption         =   "EDITA EXPEDIENTE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   10
      Top             =   120
      Width           =   1395
   End
   Begin VB.Label LblIDTipoExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDTipoExpediente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2820
      TabIndex        =   7
      Tag             =   "Daton"
      Top             =   3360
      Visible         =   0   'False
      Width           =   1725
   End
   Begin VB.Label LblIDRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDRegion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   4860
      TabIndex        =   6
      Tag             =   "Daton"
      Top             =   4260
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label LblIDProvincia 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDProvincia"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   2280
      TabIndex        =   5
      Tag             =   "Daton"
      Top             =   4200
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.Label LblIDDistrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDDistrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   9780
      TabIndex        =   4
      Tag             =   "Daton"
      Top             =   4140
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.Label LblIDMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDMateria"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   3
      Tag             =   "Daton"
      Top             =   3540
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.Label LblIDProcedencia 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDProcedencia"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7200
      TabIndex        =   2
      Tag             =   "Daton"
      Top             =   4440
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label LblCodigoExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LblCodigoExpediente"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   6660
      TabIndex        =   0
      Top             =   3480
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00C00000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   615
      Left            =   60
      Shape           =   4  'Rounded Rectangle
      Top             =   60
      Width           =   1515
   End
End
Attribute VB_Name = "FrmEditaExpediente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGOEXPEDIENTE As Double, IDTIPO As Integer
Private EXPEDIENTE As String, AÑO, IDPROCEDENCIA As String
Private UBIGEO As String * 6, IDMATERIA As Double







Private Sub CmdGraba_Click()
   Call VariableExpediente
   sSql = "UPDATE Expediente SET fechaedicion = GETDATE(), edicion = '?', idtipo = '?', expediente = ?, año = ?, idprocedencia = '?', " & _
   "idmateria = '?', ubigeo = '?' WHERE codigo = '?' "
   PEjecuta SQLParams(sSql, Glo.IDUSUARIO, IDTIPO, EXPEDIENTE, AÑO, IDPROCEDENCIA, IDMATERIA, UBIGEO, CODIGOEXPEDIENTE)
   TConsulta.Pin = True
   Unload Me
End Sub





Private Sub CmdProvincia_Click()

  If Val(Trim(LblIDRegion.Caption)) = 0 Then Exit Sub

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Provincia"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  Me.Visible = False
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDProvincia.Caption = TConsulta.ID
     LblProvincia.Caption = TConsulta.NOMBRE
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
  End If
     FrmEditaExpediente.Show vbModal
End Sub



Private Sub CmdSalir_Click()
 Unload Me
End Sub

Private Sub Form_Load()

  Call PActualiza(SQLParams(" AND Expediente.codigo = '?' ", TConsulta.ID))
  If RsC.RecordCount <> 0 Then
     LblCodigoExpediente.Caption = "" & RsC!Codigo
     TxtExpediente.Text = "" & RsC!EXPEDIENTE
     
     If Not IsNull(RsC!AÑO) Then TxtAño.Value = "01/01/" & RsC!AÑO
     
     LblIDTipoExpediente.Caption = "" & RsC!IDTIPO
     LblTipoExpediente.Caption = " " & RsC!tipo
          
     LblIDProcedencia.Caption = "" & RsC!IDPROCEDENCIA
     LblProcedencia.Caption = " " & RsC!Procedencia
     
     LblIDRegion.Caption = "" & RsC!IDREGION
     LblRegion.Caption = " " & RsC!Region
     
     LblIDProvincia.Caption = "" & RsC!IDPROVINCIA
     LblProvincia.Caption = " " & RsC!Provincia
     
     LblIDDistrito.Caption = "" & RsC!IDDISTRITO
     LblDistrito.Caption = " " & RsC!Distrito
     
     LblIDMateria.Caption = "" & RsC!IDMATERIA
     LblMateria.Caption = " " & RsC!Materia
  End If


  Call PObj(Me, False, True)

End Sub
Private Sub VariableExpediente()

  CODIGOEXPEDIENTE = Val(Trim(LblCodigoExpediente.Caption))
  IDTIPO = Val(Trim(LblIDTipoExpediente.Caption))
  
  If Val(Trim(TxtExpediente.Text)) <> 0 Then
     EXPEDIENTE = "'" & Val(Trim(TxtExpediente.Text)) & "'"
     AÑO = "'" & Format(TxtAño.Value, "yyyy") & "'"
   Else
     EXPEDIENTE = "NULL"
     AÑO = "NULL"
  End If
  
  IDPROCEDENCIA = Val(LblIDProcedencia.Caption)
    
  IDMATERIA = Val(LblIDMateria.Caption)
  
 
  UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
  String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
  String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)



End Sub

Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
       If Val(Trim(LblIDProvincia.Caption)) = 0 Then Exit Sub
       TConsulta.Pin = False
       TConsulta.NOMBRE = "Distrito"
       TConsulta.ID = Val(Trim(LblIDRegion.Caption))
       TConsulta.IDD = Val(Trim(LblIDProvincia.Caption))
       Me.Visible = False
       FrmBuscaTipo.Show vbModal
       If TConsulta.Pin = True Then
          LblIDDistrito.Caption = TConsulta.ID
          LblDistrito.Caption = TConsulta.NOMBRE
          LblDistrito.ToolTipText = TConsulta.NOMBRE
       End If
       FrmEditaExpediente.Show vbModal
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
       LblDistrito.ToolTipText = ""
    End If
End Sub

Private Sub LblMateria_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
        TConsulta.Pin = False
        TConsulta.NOMBRE = "Materia"
        Me.Visible = False
        FrmBuscaTipo.Show vbModal
        If TConsulta.Pin = True Then
           LblIDMateria.Caption = TConsulta.ID
           LblMateria.Caption = TConsulta.NOMBRE
           LblMateria.ToolTipText = TConsulta.NOMBRE
        End If
        FrmEditaExpediente.Show vbModal
     ElseIf Button = 2 Then
       LblIDMateria.Caption = 0
       LblMateria.Caption = ""
       LblMateria.ToolTipText = ""
    End If
End Sub

Private Sub LblProcedencia_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
        TConsulta.Pin = False
        TConsulta.NOMBRE = "Procedencia"
        Me.Visible = False
        FrmBuscaTipo.Show vbModal
        If TConsulta.Pin = True Then
           LblIDProcedencia.Caption = TConsulta.ID
           LblProcedencia.Caption = TConsulta.NOMBRE
           LblProcedencia.ToolTipText = TConsulta.NOMBRE
        End If
        FrmEditaExpediente.Show vbModal
     ElseIf Button = 2 Then
       LblIDProcedencia.Caption = 0
       LblProcedencia.Caption = ""
       LblProcedencia.ToolTipText = ""
    End If
End Sub

Private Sub LblProvincia_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
          If Val(Trim(LblIDRegion.Caption)) = 0 Then Exit Sub
        
          TConsulta.Pin = False
          TConsulta.NOMBRE = "Provincia"
          TConsulta.ID = Val(Trim(LblIDRegion.Caption))
          Me.Visible = False
          FrmBuscaTipo.Show vbModal
          If TConsulta.Pin = True Then
             LblIDProvincia.Caption = TConsulta.ID
             LblProvincia.Caption = TConsulta.NOMBRE
             LblDistrito.Caption = ""
             LblIDDistrito.Caption = ""
          End If
             FrmEditaExpediente.Show vbModal
     ElseIf Button = 2 Then
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub LblRegion_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Region"
  Me.Visible = False
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDRegion.Caption = TConsulta.ID
     LblRegion.Caption = TConsulta.NOMBRE
          
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""

  End If
  FrmEditaExpediente.Show vbModal
     ElseIf Button = 2 Then
       LblIDRegion.Caption = 0
       LblRegion.Caption = ""
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub
Private Sub PActualiza(Optional sCriterio As String = "")

  sSql = "SELECT Expediente.codigo AS Codigo, TipoExpediente.nombre AS tipo, Expediente.idtipo AS idtipo, " & _
  "REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) AS expediente, " & _
  "Expediente.año AS año, Expediente.idprocedencia AS idprocedencia, Procedencia.nombre AS procedencia, " & _
  "Materia.nombre AS Materia, Expediente.idmateria AS idmateria, " & _
  "Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito as Distrito, " & _
  "Ubigeo.ubiregion AS idregion, Ubigeo.ubiprovincia AS idprovincia, Ubigeo.ubidistrito AS iddistrito, Ubigeo.ubigeo AS ubigeo " & _
  "FROM Expediente " & _
  "LEFT JOIN Ubigeo ON Expediente.ubigeo = Ubigeo.ubigeo " & _
  "LEFT JOIN Materia ON Expediente.idmateria = Materia.codigo " & _
  "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
  "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
  "WHERE Expediente.codigo <> 0 ? "
  PConsulta 0, SQLParams(sSql, sCriterio)

End Sub

Private Sub LblTipoExpediente_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 1 Then
        TConsulta.Pin = False
        TConsulta.NOMBRE = "TipoExpediente"
        Me.Visible = False
        FrmBuscaTipo.Show vbModal
        If TConsulta.Pin = True Then
           LblIDTipoExpediente.Caption = TConsulta.ID
           LblTipoExpediente.Caption = TConsulta.NOMBRE
           LblTipoExpediente.ToolTipText = TConsulta.NOMBRE
        End If
        FrmEditaExpediente.Show vbModal
     ElseIf Button = 2 Then
       LblIDTipoExpediente.Caption = 0
       LblTipoExpediente.Caption = ""
       LblTipoExpediente.ToolTipText = ""
    End If
End Sub
