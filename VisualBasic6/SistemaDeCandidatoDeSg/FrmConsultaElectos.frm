VERSION 5.00
Begin VB.Form FrmConsultaElecto 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Consulta de Candidatos Electos"
   ClientHeight    =   7275
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   10650
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   10650
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox LstReporte 
      BackColor       =   &H00000000&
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
      Height          =   600
      ItemData        =   "FrmConsultaElectos.frx":0000
      Left            =   5580
      List            =   "FrmConsultaElectos.frx":0002
      Style           =   1  'Checkbox
      TabIndex        =   34
      Top             =   2580
      Width           =   2235
   End
   Begin VB.CommandButton CmdExcel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Reporte"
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
      Left            =   900
      Picture         =   "FrmConsultaElectos.frx":0004
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Reporte en Excel"
      Top             =   6240
      Width           =   800
   End
   Begin VB.ListBox LstLista 
      BackColor       =   &H00000000&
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
      Height          =   870
      ItemData        =   "FrmConsultaElectos.frx":1CCE
      Left            =   60
      List            =   "FrmConsultaElectos.frx":1CD0
      Style           =   1  'Checkbox
      TabIndex        =   32
      Top             =   3780
      Width           =   1995
   End
   Begin VB.ListBox LstProceso 
      BackColor       =   &H00000000&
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
      Height          =   1140
      ItemData        =   "FrmConsultaElectos.frx":1CD2
      Left            =   60
      List            =   "FrmConsultaElectos.frx":1CD4
      Style           =   1  'Checkbox
      TabIndex        =   31
      Top             =   60
      Width           =   10515
   End
   Begin VB.ListBox LstOrganizacion 
      BackColor       =   &H00000000&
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
      Height          =   1140
      ItemData        =   "FrmConsultaElectos.frx":1CD6
      Left            =   75
      List            =   "FrmConsultaElectos.frx":1CD8
      Style           =   1  'Checkbox
      TabIndex        =   30
      Top             =   2580
      Width           =   4155
   End
   Begin VB.ListBox LstEstado 
      BackColor       =   &H00000000&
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
      Height          =   1680
      ItemData        =   "FrmConsultaElectos.frx":1CDA
      Left            =   7920
      List            =   "FrmConsultaElectos.frx":1CDC
      Style           =   1  'Checkbox
      TabIndex        =   29
      Top             =   3240
      Width           =   2625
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
      Left            =   1740
      Picture         =   "FrmConsultaElectos.frx":1CDE
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Salir del Formulario"
      Top             =   6420
      Width           =   600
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
      Left            =   60
      Picture         =   "FrmConsultaElectos.frx":29A8
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   6240
      Width           =   800
   End
   Begin VB.CommandButton CmdJurado 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   7200
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaElectos.frx":4672
      Style           =   1  'Graphical
      TabIndex        =   23
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   1500
      Width           =   50
   End
   Begin VB.CommandButton CmdOrganizacion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   60
      Picture         =   "FrmConsultaElectos.frx":47BC
      Style           =   1  'Graphical
      TabIndex        =   19
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
      Top             =   1500
      Width           =   50
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   60
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaElectos.frx":4906
      Style           =   1  'Graphical
      TabIndex        =   9
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   2145
      Width           =   50
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2865
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaElectos.frx":4A50
      Style           =   1  'Graphical
      TabIndex        =   8
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   2145
      Width           =   50
   End
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5940
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaElectos.frx":4B9A
      Style           =   1  'Graphical
      TabIndex        =   7
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   2145
      Width           =   50
   End
   Begin VB.ComboBox CboEstadistica 
      BackColor       =   &H00000000&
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
      Height          =   360
      Left            =   6120
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   5295
      Visible         =   0   'False
      Width           =   3540
   End
   Begin VB.OptionButton OptVoto 
      BackColor       =   &H00000000&
      Caption         =   "Estadisticas"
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
      Height          =   300
      Index           =   2
      Left            =   4440
      TabIndex        =   5
      Top             =   5370
      Width           =   1830
   End
   Begin VB.OptionButton OptVoto 
      BackColor       =   &H00000000&
      Caption         =   "Electos"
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
      Height          =   225
      Index           =   0
      Left            =   4380
      TabIndex        =   4
      Top             =   2580
      Value           =   -1  'True
      Width           =   1455
   End
   Begin VB.OptionButton OptVoto 
      BackColor       =   &H00000000&
      Caption         =   "Votos"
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
      Height          =   225
      Index           =   1
      Left            =   4440
      TabIndex        =   3
      Top             =   5070
      Width           =   1530
   End
   Begin VB.TextBox TxtDetalle 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   1440
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   5760
      Width           =   9135
   End
   Begin VB.ListBox LstTipo 
      BackColor       =   &H00000000&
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
      Height          =   1680
      ItemData        =   "FrmConsultaElectos.frx":4CE4
      Left            =   5580
      List            =   "FrmConsultaElectos.frx":4CE6
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   3240
      Width           =   2265
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Jurado Electoral Especial"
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
      Left            =   7200
      TabIndex        =   26
      Tag             =   "No"
      Top             =   1260
      Width           =   2445
   End
   Begin VB.Label LblJurado 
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
      Height          =   360
      Left            =   7200
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   1500
      Width           =   3330
   End
   Begin VB.Label LblIdJurado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIdJurado"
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
      Left            =   8775
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   1260
      Visible         =   0   'False
      Width           =   1110
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Organi&zacion Politica"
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
      Left            =   60
      TabIndex        =   22
      Tag             =   "No"
      Top             =   1275
      Width           =   2040
   End
   Begin VB.Label LblOrganizacion 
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
      Height          =   360
      Left            =   75
      TabIndex        =   21
      ToolTipText     =   "Hacer un Click para Borrar la Organizacion Politica"
      Top             =   1500
      Width           =   6975
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDOrganizacion"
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
      Left            =   3600
      TabIndex        =   20
      Top             =   1260
      Visible         =   0   'False
      Width           =   1470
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
      Left            =   60
      TabIndex        =   18
      Top             =   1905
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
      Left            =   960
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   1905
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label LblIDProvincia 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDProvincia"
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
      Left            =   4365
      TabIndex        =   16
      Tag             =   "Dato"
      Top             =   1905
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label LblIDDistrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDDistrito"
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
      Left            =   7515
      TabIndex        =   15
      Tag             =   "Dato"
      Top             =   1905
      Visible         =   0   'False
      Width           =   915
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
      Height          =   360
      Left            =   75
      TabIndex        =   14
      Tag             =   "Dato"
      Top             =   2145
      Width           =   2625
   End
   Begin VB.Label LblProvincia 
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
      Height          =   360
      Left            =   2925
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   2145
      Width           =   2955
   End
   Begin VB.Label LblDistrito 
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
      Height          =   360
      Left            =   5925
      TabIndex        =   12
      Tag             =   "Dato"
      Top             =   2145
      Width           =   4650
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Provincia"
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
      Left            =   2880
      TabIndex        =   11
      Tag             =   "No"
      Top             =   1905
      Width           =   885
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Distrito"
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
      Left            =   6015
      TabIndex        =   10
      Tag             =   "No"
      Top             =   1905
      Width           =   705
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Encabezado"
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
      Left            =   60
      TabIndex        =   0
      Tag             =   "No"
      Top             =   5760
      Width           =   1185
   End
End
Attribute VB_Name = "FrmConsultaElecto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Type ME1
  BuscaCandidato As String
  BuscaLista As String
  DETALLE As String
End Type
Private Tbusca As ME1

Function Pbusca() As Boolean

   Dim sStringTemp As String
   Pbusca = False
   Tbusca.BuscaLista = ""
   Tbusca.BuscaCandidato = ""
   Tbusca.DETALLE = ""
     
   'Proceso Electoral
   sStringTemp = ""
   For i = 0 To LstProceso.ListCount - 1
       If LstProceso.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Lista.idproceso <> '" & LstProceso.ItemData(i) & "'   "
       End If
   Next i
   Tbusca.BuscaLista = sStringTemp
   
   'Organizacion Politica
   sStringTemp = ""
   For i = 0 To LstOrganizacion.ListCount - 1
       If LstOrganizacion.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Organizacion.idtipo <> '" & LstOrganizacion.ItemData(i) & "'   "
       End If
   Next i
   Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
   
  'Tipo de Candidato
   sStringTemp = ""
  For i = 0 To LstTipo.ListCount - 1
      If LstTipo.Selected(i) = False Then
         sStringTemp = sStringTemp & " AND Candidato.idtipoelecto <> '" & LstTipo.ItemData(i) & "'   "
      End If
  Next i
  Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
   
  'Estado de Candidatos
  For i = 0 To LstEstado.ListCount - 1
      If LstEstado.Selected(i) = False Then
         sStringTemp = sStringTemp & " AND Candidato.idestadoelecto <> '" & LstEstado.ItemData(i) & "'   "
      End If
  Next i
  Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
  
  'Tipo de Listas
  sStringTemp = ""
  For i = 0 To LstLista.ListCount - 1
      If LstLista.Selected(i) = False Then
         sStringTemp = sStringTemp & " AND Lista.idtipo <> '" & LstLista.ItemData(i) & "'   "
      End If
  Next i
  Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
  
  If Val(Trim(LblIDDistrito.Caption)) <> 0 Then
     Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.ubidistrito = '" & Trim(LblIDDistrito.Caption) & "' "
  End If
  If Val(Trim(LblIDProvincia.Caption)) <> 0 Then
     Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.ubiprovincia = '" & Trim(LblIDProvincia.Caption) & "' "
  End If
  If Val(Trim(LblIDRegion.Caption)) <> 0 Then
     Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.ubiregion = '" & Trim(LblIDRegion.Caption) & "' "
  End If
  If Val(Trim(LblIdJurado.Caption)) <> 0 Then
     Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.idjurado = '" & Trim(LblIdJurado.Caption) & "' "
  End If
  If Val(Trim(LblIDOrganizacion.Caption)) <> 0 Then
     Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Lista.idorganizacion = '" & Trim(LblIDOrganizacion.Caption) & "' "
  End If
  
  
  If Trim(Tbusca.BuscaLista) <> "" Then
     Pbusca = True
  End If
  

End Function

Private Sub CmdAceptar_Click()
   If Pbusca = True Then
      If OptVoto(0).Value = True Then
         Call BasConsultaElecto.PReporte(Tbusca.BuscaLista & Tbusca.BuscaCandidato, _
         Tbusca.DETALLE, LstReporte.Selected(1))
             
             
'            ElseIf CboTipo.ListIndex = 1 Then
'            Call BasConsultaElecto.PConUbicacionRegional(Buscar, BuscaCandidato, DETALLE, sOrganizacion, sExcel)
'         End If
'        ElseIf OptVoto(1).Value = True Then
'          If OptReporte(0).Value = True Then
'             Call BasConsultaElecto.PConUbicacionVoto(Buscar, DETALLE)
'         ElseIf OptReporte(1).Value = True Then
'             Call BasConsultaElecto.PConUbicacionVoto(Buscar, DETALLE, True)
'         End If
'        ElseIf OptVoto(2).Value = True Then
'            Call BasConsultaElecto.PConResumenElectoJurado(Buscar, DETALLE, sDetalle)
      End If
   End If
End Sub

Private Sub CmdDistrito_Click()

  If Val(Trim(LblIDProvincia.Caption)) = 0 Then Exit Sub

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Distrito"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  TConsulta.IDD = Val(Trim(LblIDProvincia.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDDistrito.Caption = TConsulta.ID
     LblDistrito.Caption = TConsulta.NOMBRE
  End If
  

End Sub

Private Sub CmdExcel_Click()

    If Pbusca = True Then
       Call BasConsultaElecto.PConUbicacion(Tbusca.BuscaLista, "", False, True)
    End If
    
End Sub

Private Sub CmdJurado_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Jurado"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIdJurado.Caption = TConsulta.ID
     LblJurado.Caption = TConsulta.NOMBRE
  End If
End Sub



Private Sub CmdOrganizacion_Click()

  
  Glo.CONSULTA = "Organizacion"
  
  TOrganizacion.Pin = False
  FrmBuscaOrganizacion.Show vbModal
  
  If TOrganizacion.Pin = True Then

     LblIDRegion.Caption = ""
     LblRegion.Caption = ""
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblIDDistrito.Caption = ""
     LblDistrito.Caption = ""

  
     LblIDOrganizacion.Caption = TOrganizacion.CODIGO
     LblOrganizacion.Caption = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
     LblOrganizacion.ToolTipText = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
    
     LblIDRegion.Caption = "" & TOrganizacion.IDREGION
     LblRegion.Caption = "" & TOrganizacion.REGION

     LblIDProvincia.Caption = "" & TOrganizacion.IDPROVINCIA
     LblProvincia.Caption = "" & TOrganizacion.PROVINCIA

     LblIDDistrito.Caption = "" & TOrganizacion.IDDISTRITO
     LblDistrito.Caption = "" & TOrganizacion.DISTRITO
  End If
End Sub

Private Sub CmdProvincia_Click()
  If Val(Trim(LblIDRegion.Caption)) = 0 Then Exit Sub

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Provincia"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDProvincia.Caption = TConsulta.ID
     LblProvincia.Caption = TConsulta.NOMBRE
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
     CmdDistrito.SetFocus
  End If
  
End Sub

Private Sub CmdRegion_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Region"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDRegion.Caption = TConsulta.ID
     LblRegion.Caption = TConsulta.NOMBRE
          
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
     CmdProvincia.SetFocus
  End If

End Sub

Private Sub CmdSale_Click()
  Unload Me
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
  
  Call PLlenaRegistro

  
  CboEstadistica.AddItem "Resumen"
  CboEstadistica.AddItem "Resumen y Detalle"
  CboEstadistica.ListIndex = 0
  

End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Call Cerrar
End Sub






Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub





Private Sub LblJurado_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdJurado_Click
     ElseIf Button = 2 Then
       LblIdJurado.Caption = 0
       LblJurado.Caption = ""
    End If
End Sub

Private Sub LblOrganizacion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdOrganizacion_Click
     ElseIf Button = 2 Then
       LblIDOrganizacion.Caption = 0
       LblOrganizacion.Caption = ""
    End If
End Sub

Private Sub LblProvincia_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdProvincia_Click
     ElseIf Button = 2 Then
       LblIDProvincia.Caption = 0
       LblIDDistrito.Caption = 0
       LblProvincia.Caption = ""
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub PLlenaRegistro()
      PConsulta 0, "SELECT CODIGO, NOMBRE FROM TipoCandidato ORDER BY CODIGO"
      If RsC.RecordCount > 0 Then RsC.MoveFirst
      For i = 0 To RsC.RecordCount - 1
          LstTipo.AddItem "" & RsC!NOMBRE
          LstTipo.ItemData(LstTipo.NewIndex) = "" & RsC!CODIGO
          LstTipo.Selected(LstTipo.NewIndex) = True
          RsC.MoveNext
      Next i
      
      PConsulta 0, "SELECT codigo, nombre FROM TipoProceso"
      If RsC.RecordCount > 0 Then RsC.MoveFirst
      For i = 0 To RsC.RecordCount - 1
          LstProceso.AddItem "" & RsC!NOMBRE
          LstProceso.ItemData(LstProceso.NewIndex) = "" & RsC!CODIGO
          LstProceso.Selected(LstProceso.NewIndex) = True
          RsC.MoveNext
      Next i
      
      PConsulta 0, "SELECT codigo, nombre, activo FROM TipoEstadoElecto"
      If RsC.RecordCount > 0 Then RsC.MoveFirst
      For i = 0 To RsC.RecordCount - 1
          LstEstado.AddItem "" & RsC!NOMBRE
          LstEstado.ItemData(LstEstado.NewIndex) = "" & RsC!CODIGO
          If RsC!ACTIVO = "1" Then
             LstEstado.Selected(LstEstado.NewIndex) = True
          End If
          RsC.MoveNext
      Next i

      LstReporte.AddItem "Ver Organización"
      LstReporte.Selected(LstReporte.NewIndex) = True
      LstReporte.AddItem "Ver Candidatos"
      
      LstOrganizacion.AddItem "Organización Politica Nacional"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "1"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      LstOrganizacion.AddItem "Organización Politica Regional"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "2"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      LstOrganizacion.AddItem "Organización Politica Local Provincial"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "3"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      LstOrganizacion.AddItem "Organización Politica Local Distrital"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "4"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      
      LstLista.AddItem "Lista Regional"
      LstLista.ItemData(LstLista.NewIndex) = "1"
      LstLista.Selected(LstLista.NewIndex) = True
      LstLista.AddItem "Lista Provincial"
      LstLista.ItemData(LstLista.NewIndex) = "2"
      LstLista.Selected(LstLista.NewIndex) = True
      LstLista.AddItem "Lista Distrital"
      LstLista.ItemData(LstLista.NewIndex) = "3"
      LstLista.Selected(LstLista.NewIndex) = True


End Sub

Private Sub LblRegion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdRegion_Click
     ElseIf Button = 2 Then
       LblIDRegion.Caption = 0
       LblIDProvincia.Caption = 0
       LblIDDistrito.Caption = 0
       LblRegion.Caption = ""
       LblProvincia.Caption = ""
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub LstReporte_Click()
    If LstReporte.Selected(0) = False Then
       LstReporte.Selected(0) = True
    End If
End Sub

Private Sub OptVoto_Click(Index As Integer)
  If OptVoto(0).Value = True Then
     LstReporte.Visible = True
     LstTipo.Visible = True
     LstEstado.Visible = True
     CboEstadistica.Visible = False
   ElseIf OptVoto(1).Value = True Then
     LstReporte.Visible = False
     LstTipo.Visible = False
     LstEstado.Visible = False
     CboEstadistica.Visible = False
   ElseIf OptVoto(2).Value = True Then
     LstReporte.Visible = False
     LstTipo.Visible = False
     LstEstado.Visible = False
     CboEstadistica.Visible = True
  End If
End Sub
