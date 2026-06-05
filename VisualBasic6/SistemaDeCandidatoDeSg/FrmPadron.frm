VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmPadron 
   BackColor       =   &H000040C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Ciudadanos"
   ClientHeight    =   7890
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10905
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmPadron.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7890
   ScaleWidth      =   10905
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   10200
      Picture         =   "FrmPadron.frx":17CE
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Salir del Formulario"
      Top             =   7080
      Width           =   600
   End
   Begin VB.CommandButton CmdBuscar 
      Appearance      =   0  'Flat
      Caption         =   "&Busc"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   9540
      Picture         =   "FrmPadron.frx":2498
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Buscar"
      Top             =   7080
      Width           =   600
   End
   Begin VB.TextBox TxtApellidoM 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   2475
      MaxLength       =   100
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   315
      Width           =   2220
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   4800
      MaxLength       =   150
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   315
      Width           =   2970
   End
   Begin VB.TextBox TxtApellidoP 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   75
      MaxLength       =   100
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   315
      Width           =   2295
   End
   Begin VB.TextBox TxtLE 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   7875
      MaxLength       =   8
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   315
      Width           =   1395
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmPadron.frx":3162
      Height          =   6300
      Left            =   60
      TabIndex        =   8
      Top             =   720
      Width           =   10785
      _ExtentX        =   19024
      _ExtentY        =   11113
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   21
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   1
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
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
      Left            =   4800
      TabIndex        =   4
      Tag             =   "No"
      Top             =   15
      Width           =   735
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido &Paterno"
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
      TabIndex        =   0
      Tag             =   "No"
      Top             =   15
      Width           =   1590
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido &Materno"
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
      Left            =   2475
      TabIndex        =   2
      Tag             =   "No"
      Top             =   15
      Width           =   1635
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&LE/DNI"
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
      Left            =   7875
      TabIndex        =   6
      Tag             =   "No"
      Top             =   15
      Width           =   660
   End
End
Attribute VB_Name = "FrmPadron"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Double, IDLISTA As Double, IDORGANIZACION As Double
Private FECHA As String, TIPO As String, NOMBRE As String
Private APELLIDOP As String, APELLIDOM As String, NUMERO As Integer
Private LE As String, SEXO As String * 1, EDAD As Integer
Private VERIFICA As String * 1

Private Sub CmdBuscar_Click()
  Call PActualizaCandidato
End Sub

Private Sub CmdSalir_Click()
  Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Resize()
  Call PosicionarControles
End Sub







Private Sub PosicionarControles()
 ' FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 50

  'FraBuscar.Move FraBotones.Left, FraBotones.Top

End Sub





Private Sub PActualizaCandidato()
  Dim Busca As String
  Busca = ""
  
  If Trim(TxtNombre.Text) <> "" Then
     Busca = " AND nombre like '%" & Trim(TxtNombre.Text) & "%' "
  End If
  
 If Trim(TxtApellidoP.Text) <> "" Then
     Busca = Busca & " AND apepat = '" & Trim(TxtApellidoP.Text) & "' "
  End If
  
  If Trim(TxtApellidoM.Text) <> "" Then
     Busca = Busca & " AND apemat = '" & Trim(TxtApellidoM.Text) & "' "
  End If
  
  If Trim(TxtLE.Text) <> "" Then
     Busca = Busca & " AND numdle = '" & Trim(TxtLE.Text) & "' "
  End If

  If Trim(Busca) = "" Then
     MsgBox ("No se Hizo Ninguna Consulta")
     Exit Sub
  End If

 If Cn2.State = adStateClosed Then Exit Sub
    If RsPadron.State = adStateOpen Then RsPadron.Close
    sSql = "SELECT COUNT(numdle) FROM Padron " & _
           "WHERE numdle <> '4' ? "
    RsPadron.Source = SQLParams(sSql, Busca)
On Error Resume Next
    RsPadron.Open

   If Err Then
On Error GoTo 0
      GoTo 10
   End If
On Error GoTo 0
   If RsPadron.RecordCount <> 0 Then
      If RsPadron(0) > 200 Then
10:
          MsgBox ("La Cantidad de Registros es mayor que 200")
          If RsPadron.State = adStateOpen Then RsPadron.Close
          Exit Sub
       End If
    End If
 
  If RsPadron.State = adStateOpen Then RsPadron.Close
  sSql = "SELECT nombre AS Nombre, apepat AS Apellido_Paterno, apemat AS Apellido_Materno, " & _
  "numdle AS LE_DNI,  CASE WHEN codsex = '1' THEN 'Masculino' ELSE 'Femenino' END AS Sexo, " & _
  "Ubigeo.nomdpt AS Departamento, Ubigeo.nompro AS Provincia, Ubigeo.nomdis AS Disrito, " & _
  "CONVERT ( datetime , fecnac,103) AS Nacimiento " & _
  "FROM Padron,Ubigeo WHERE  numdle <> '4' AND Padron.coddep = Ubigeo.coddep AND " & _
  "Padron.codpro = Ubigeo.codpro AND Padron.coddis = Ubigeo.coddis ? "
    RsPadron.Source = SQLParams(sSql, Busca)
    RsPadron.Open
  
  If RsPadron.RecordCount <> 0 Then
     Set DataGrid1.DataSource = RsPadron
   ElseIf RsPadron.RecordCount = 0 Then
     MsgBox ("No Hay Registros")
  End If

  
  
End Sub




