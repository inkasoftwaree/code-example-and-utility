VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmBuscaCandidato 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Busca Candidato"
   ClientHeight    =   5280
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   10845
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5280
   ScaleWidth      =   10845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdBuscar 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   7860
      Picture         =   "FrmBuscaCandidato.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Seleccionar Ubicacion"
      Top             =   75
      Width           =   600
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
      Left            =   4125
      MaxLength       =   150
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   315
      Width           =   2000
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
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   315
      Width           =   2000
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
      Left            =   2100
      MaxLength       =   100
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   315
      Width           =   2000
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
      Left            =   6150
      MaxLength       =   8
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   315
      Width           =   1620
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
      Left            =   9225
      Picture         =   "FrmBuscaCandidato.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   1620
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
      Left            =   10125
      Picture         =   "FrmBuscaCandidato.frx":2994
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir del Formulario"
      Top             =   1800
      Width           =   600
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmBuscaCandidato.frx":365E
      Height          =   2610
      Left            =   75
      TabIndex        =   10
      Top             =   2625
      Width           =   10725
      _ExtentX        =   18918
      _ExtentY        =   4604
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   16
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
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
   Begin VB.Label LblIDCandidato 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   " -"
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
      Height          =   240
      Left            =   9975
      TabIndex        =   30
      Tag             =   "No"
      Top             =   750
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado ELeccion"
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
      Left            =   8625
      TabIndex        =   29
      Tag             =   "No"
      Top             =   225
      Width           =   1620
   End
   Begin VB.Label LblEstadoEleccion 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   8625
      TabIndex        =   28
      Tag             =   "No"
      Top             =   450
      Width           =   165
   End
   Begin VB.Label LblUbicacion 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   2250
      TabIndex        =   27
      Tag             =   "No"
      Top             =   2400
      Width           =   165
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Ubicacion"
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
      Left            =   2250
      TabIndex        =   26
      Tag             =   "No"
      Top             =   2175
      Width           =   945
   End
   Begin VB.Label LblLista 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   75
      TabIndex        =   25
      Tag             =   "No"
      Top             =   2400
      Width           =   165
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Lista"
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
      TabIndex        =   24
      Tag             =   "No"
      Top             =   2175
      Width           =   465
   End
   Begin VB.Label LblEstado 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   75
      TabIndex        =   23
      Tag             =   "No"
      Top             =   975
      Width           =   165
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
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
      TabIndex        =   22
      Tag             =   "No"
      Top             =   750
      Width           =   675
   End
   Begin VB.Label LblProceso 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   75
      TabIndex        =   21
      Tag             =   "No"
      Top             =   1500
      Width           =   165
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso Electoral"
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
      TabIndex        =   20
      Tag             =   "No"
      Top             =   1275
      Width           =   1710
   End
   Begin VB.Label LblOrganizacion 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   240
      Left            =   75
      TabIndex        =   19
      Tag             =   "No"
      Top             =   1950
      Width           =   105
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Organización Politica a que pertenece"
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
      TabIndex        =   18
      Tag             =   "No"
      Top             =   1725
      Width           =   3750
   End
   Begin VB.Label LblCargo 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   1425
      TabIndex        =   17
      Tag             =   "No"
      Top             =   975
      Width           =   165
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cargo a que postula"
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
      Left            =   1425
      TabIndex        =   16
      Tag             =   "No"
      Top             =   750
      Width           =   1995
   End
   Begin VB.Label LblLE 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   8175
      TabIndex        =   15
      Tag             =   "No"
      Top             =   975
      Width           =   165
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "LE/DNI"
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
      Left            =   8175
      TabIndex        =   14
      Tag             =   "No"
      Top             =   750
      Width           =   660
   End
   Begin VB.Label LblNombre 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   " -"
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
      Height          =   240
      Left            =   3750
      TabIndex        =   13
      Tag             =   "No"
      Top             =   975
      Width           =   165
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre Completo"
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
      Left            =   3750
      TabIndex        =   12
      Tag             =   "No"
      Top             =   750
      Width           =   1725
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre"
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
      Left            =   4125
      TabIndex        =   9
      Tag             =   "No"
      Top             =   75
      Width           =   735
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido Paterno"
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
      TabIndex        =   8
      Tag             =   "No"
      Top             =   75
      Width           =   1590
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido Materno"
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
      Left            =   2100
      TabIndex        =   7
      Tag             =   "No"
      Top             =   75
      Width           =   1635
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "LE/DNI"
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
      Left            =   6150
      TabIndex        =   6
      Tag             =   "No"
      Top             =   75
      Width           =   660
   End
End
Attribute VB_Name = "FrmBuscaCandidato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdAceptar_Click()
 sSql = "SELECT Top 50 Organizacion.denominacion AS Organizacion, TipoProceso.nombre AS proceso, " & _
 "TipoCandidato.nombre AS Cargo, Ubigeo.ubigeo AS ubigeo, " & _
 "CASE WHEN Lista.idtipo = 1 THEN 'REGIONAL' WHEN Lista.idtipo = 2 THEN 'PROVINCIAL' " & _
 "WHEN Lista.idtipo = 3 THEN 'DISTRITAL' END AS lista, " & _
 "CASE WHEN Candidato.electo = '1' THEN 'ELECTO' ELSE 'SIN ELEGIR'  END AS Estado_Eleccion, " & _
 "Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombrecompleto, " & _
 "Candidato.le AS le, Clase.nombre AS Estado, " & _
 "Ubigeo.region AS Region, Ubigeo.provincia AS Provincia, Ubigeo.distrito AS Distrito, " & _
 "Candidato.nombre AS Nombre, Candidato.apellidop AS Apellidop, Candidato.apellidom AS Apellidom " & _
 "FROM Candidato LEFT JOIN Lista On Candidato.idlista = Lista.codigo " & _
 "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
 "LEFT JOIN TipoProceso ON Lista.idproceso = TipoProceso.codigo " & _
 "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
 "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
 "LEFT JOIN TipoCandidato ON Candidato.idtipo = TipoCandidato.codigo " & _
 "WHERE Candidato.codigo = ?  "
 PConsulta 100, SQLParams(sSql, Val(Trim(LblIDCandidato.Caption)))
 
 Set RepCandidato.DataSource = RShape

  RepCandidato.Sections("sección1").Controls("TxtCargo").DataField = "cargo"
  RepCandidato.Sections("sección1").Controls("TxtEstado").DataField = "estado"
  RepCandidato.Sections("sección1").Controls("TxtNombre").DataField = "nombrecompleto"
  RepCandidato.Sections("sección1").Controls("TxtLE").DataField = "le"
  RepCandidato.Sections("sección1").Controls("TxtOrganizacion").DataField = "organizacion"
  RepCandidato.Sections("sección1").Controls("TxtProceso").DataField = "proceso"
  RepCandidato.Sections("sección1").Controls("TxtUbigeo").DataField = "ubigeo"
    
  RepCandidato.Sections("sección1").Controls("TxtRegion").DataField = "region"
  RepCandidato.Sections("sección1").Controls("TxtProvincia").DataField = "provincia"
  RepCandidato.Sections("sección1").Controls("TxtDistrito").DataField = "distrito"
  RepCandidato.Sections("sección1").Controls("TxtLista").DataField = "lista"
  RepCandidato.Sections("sección1").Controls("TxtEstadoEleccion").DataField = "estado_eleccion"
 On Error Resume Next
 Call BasDatos.VerReporte(RepCandidato, " ")
 On Error GoTo 0
End Sub

Private Sub CmdBuscar_Click()
 Dim Criterio As String
 
 
 If Trim(TxtNombre.Text) <> "" Then
     Criterio = " AND Candidato.nombre like '%" & Trim(TxtNombre.Text) & "%' "
  End If
  
 If Trim(TxtApellidoP.Text) <> "" Then
     Criterio = Criterio & " AND Candidato.apellidop = '" & Trim(TxtApellidoP.Text) & "' "
  End If
  
  If Trim(TxtApellidoM.Text) <> "" Then
     Criterio = Criterio & " AND Candidato.apellidom = '" & Trim(TxtApellidoM.Text) & "' "
  End If
  
  If Trim(TxtLE.Text) <> "" Then
     Criterio = Criterio & " AND Candidato.le = '" & Trim(TxtLE.Text) & "' "
  End If

  If Trim(Criterio) = "" Then
     MsgBox ("No se Hizo Ninguna Consulta")
     Exit Sub
  End If
 
 sSql = "SELECT Top 50 Organizacion.denominacion AS Organizacion, TipoProceso.nombre AS proceso, " & _
 "TipoCandidato.nombre AS Cargo, " & _
 "CASE WHEN Lista.idtipo = 1 THEN 'REGIONAL' WHEN Lista.idtipo = 2 THEN 'PROVINCIAL' " & _
 "WHEN Lista.idtipo = 3 THEN 'DISTRITAL' END AS lista, " & _
 "CASE WHEN Candidato.electo = '1' THEN 'ELECTO' ELSE 'SIN ELEGIR'  END AS Estado_Eleccion, " & _
 "Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombrecompleto, " & _
 "Candidato.le AS le, Clase.nombre AS Estado, " & _
 "Ubigeo.region AS Region, Ubigeo.provincia AS Provincia, Ubigeo.distrito AS Distrito, " & _
 "Candidato.nombre AS Nombre, Candidato.apellidop AS Apellidop, Candidato.apellidom AS Apellidom, Candidato.codigo AS codigo " & _
 "FROM Candidato LEFT JOIN Lista On Candidato.idlista = Lista.codigo " & _
 "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
 "LEFT JOIN TipoProceso ON Lista.idproceso = TipoProceso.codigo " & _
 "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
 "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
 "LEFT JOIN TipoCandidato ON Candidato.idtipo = TipoCandidato.codigo " & _
 "WHERE Candidato.codigo <>0 ? ORDER BY Candidato.numero "
 PConsulta 1, SQLParams(sSql, Criterio)
      
 Set DataGrid1.DataSource = Rs1
      
End Sub

Private Sub CmdSale_Click()
Unload Me
End Sub

Private Sub PMoverCursor()
If Rs1.State = adStateClosed Then Exit Sub
If Rs1.RecordCount = 0 Then Exit Sub

LblIDCandidato.Caption = "" & Rs1!CODIGO
LblProceso.Caption = "" & Rs1!proceso
LblOrganizacion.Caption = "" & Rs1!ORGANIZACION
LblCargo.Caption = "" & Rs1!cargo
LblNombre.Caption = "" & Rs1!nombrecompleto
LblLE.Caption = "" & Rs1!LE
LblEstado.Caption = "" & Rs1!Estado
LblLista.Caption = "" & Rs1!Lista
LblUbicacion.Caption = "" & "[" & Rs1!REGION & "] " & "[" & Rs1!PROVINCIA & "] " & "[" & Rs1!DISTRITO & "]"
LblEstadoEleccion.Caption = "" & Rs1!estado_eleccion

End Sub


Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
 Call PMoverCursor
End Sub

