VERSION 5.00
Begin VB.Form FrmConsultaJurado 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Consulta de Jurados"
   ClientHeight    =   1635
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   5070
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmConsultaJurado.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1635
   ScaleWidth      =   5070
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   75
      TabIndex        =   6
      Top             =   825
      Width           =   3270
      Begin VB.OptionButton OptVerCircunscripciones 
         BackColor       =   &H00000000&
         Caption         =   "Ver solo JEE"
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
         Index           =   0
         Left            =   75
         TabIndex        =   8
         Top             =   75
         Value           =   -1  'True
         Width           =   1965
      End
      Begin VB.OptionButton OptVerCircunscripciones 
         BackColor       =   &H00000000&
         Caption         =   "Ver JEE y Circunscripciones"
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
         Index           =   1
         Left            =   75
         TabIndex        =   7
         Top             =   300
         Width           =   3165
      End
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Reporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   3450
      Picture         =   "FrmConsultaJurado.frx":17CE
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   525
      Width           =   800
   End
   Begin VB.CommandButton CmdSale 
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
      Left            =   4350
      Picture         =   "FrmConsultaJurado.frx":3498
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir del Formulario"
      Top             =   705
      Width           =   600
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   90
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaJurado.frx":4162
      Style           =   1  'Graphical
      TabIndex        =   0
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   375
      Width           =   50
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Región"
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
      TabIndex        =   3
      Top             =   75
      Width           =   645
   End
   Begin VB.Label LblIDRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDRegion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   975
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   105
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   330
      Left            =   90
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   375
      Width           =   1965
   End
End
Attribute VB_Name = "FrmConsultaJurado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Buscar As String, DETALLE As String
Private Sub PJEE()
Dim SqlJurado As String, SqlCircunscripcion As String
  
  sSql = " SHAPE {SELECT Jurados.codigo AS idjurado, ' ' + Jurados.nombre as jurado, " & _
  "Jurados.telefono1 + ' ó al ' + Jurados.telefono2 as telefono, Jurados.direccion AS direccion, " & _
  "Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito " & _
  "FROM Jurados LEFT JOIN Ubigeo ON Jurados.ubigeo = Ubigeo.ubigeo  " & _
  "WHERE Jurados.codigo <> 0  ? ORDER BY Jurados.nombre} AS JURADO " & _
  "APPEND ({SELECT idjurado as idjurado, " & _
  "Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito  FROM Ubigeo ORDER BY Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito} AS PROVINCIA " & _
  "RELATE idjurado TO idjurado) "
 
  If RShape.State = adStateOpen Then RShape.Close
  RShape.Source = SQLParams(sSql, Buscar)
  RShape.Open
  
  Set RepJurado.DataSource = RShape
  
  If OptVerCircunscripciones(0).Value = True Then
       RepJurado.Sections("sección1").Visible = False
  End If

  RepJurado.Sections("Sección6").Controls("TxtJurado").DataField = "jurado"
  RepJurado.Sections("sección6").Controls("TxtSede").DataField = "direccion"
  RepJurado.Sections("sección6").Controls("TxtTelefono").DataField = "telefono"
  RepJurado.Sections("sección6").Controls("TxtRegion").DataField = "region"
  RepJurado.Sections("sección6").Controls("TxtProvincia").DataField = "provincia"
  RepJurado.Sections("sección6").Controls("TxtDistrito").DataField = "distrito"
    
  RepJurado.Sections("sección1").Controls("TxtRegionB").DataMember = "PROVINCIA"
  RepJurado.Sections("sección1").Controls("TxtRegionB").DataField = "region"
  
  RepJurado.Sections("sección1").Controls("TxtProvinciaB").DataMember = "PROVINCIA"
  RepJurado.Sections("sección1").Controls("TxtProvinciaB").DataField = "provincia"

  RepJurado.Sections("sección1").Controls("TxtDistritoB").DataMember = "PROVINCIA"
  RepJurado.Sections("sección1").Controls("TxtDistritoB").DataField = "distrito"

  On Error Resume Next
     Call BasDatos.VerReporte(RepJurado, "Relacion de JEE " & DETALLE)
  On Error GoTo 0

End Sub

Private Sub CmdAceptar_Click()
  Buscar = ""
  DETALLE = ""
  If Val(Trim(LblIDRegion.Caption)) <> 0 Then
     Buscar = " AND Ubigeo.ubiregion = " & Val(Trim(LblIDRegion.Caption))
     DETALLE = ", de la Region " & LblRegion.Caption
  End If
     
  Call PJEE

End Sub

Private Sub CmdRegion_Click()
 TConsulta.Pin = False
  TConsulta.NOMBRE = "Region"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDRegion.Caption = TConsulta.ID
     LblRegion.Caption = TConsulta.NOMBRE
  End If
End Sub

Private Sub CmdSale_Click()
   Unload Me
End Sub


Private Sub LblRegion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdRegion_Click
     ElseIf Button = 2 Then
       LblIDRegion.Caption = 0
       LblRegion.Caption = ""

    End If
End Sub
