VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmListadoLista 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8970
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9960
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
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   9960
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   6675
      Picture         =   "FrmListaEdita.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   20
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   8325
      Width           =   350
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   3225
      Picture         =   "FrmListaEdita.frx":038A
      Style           =   1  'Graphical
      TabIndex        =   19
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   8325
      Width           =   350
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   400
      Left            =   150
      Picture         =   "FrmListaEdita.frx":0714
      Style           =   1  'Graphical
      TabIndex        =   18
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   8325
      Width           =   400
   End
   Begin VB.ComboBox CboTipo 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      ItemData        =   "FrmListaEdita.frx":0E7E
      Left            =   2295
      List            =   "FrmListaEdita.frx":0E80
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Tag             =   "Dato"
      Top             =   6045
      Width           =   1800
   End
   Begin VB.CommandButton CmdRevertir 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   550
      Left            =   7725
      Picture         =   "FrmListaEdita.frx":0E82
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Cancelar"
      Top             =   5940
      Width           =   550
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   550
      Left            =   7125
      Picture         =   "FrmListaEdita.frx":1B4C
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Aceptar"
      Top             =   5940
      Width           =   550
   End
   Begin VB.CommandButton CmdGrabar 
      Appearance      =   0  'Flat
      Caption         =   "&Graba"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   800
      Left            =   9075
      Picture         =   "FrmListaEdita.frx":2416
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Graba el registro"
      Top             =   6975
      Width           =   700
   End
   Begin VB.CommandButton CmdBusca 
      Caption         =   "&Nuevo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   800
      Left            =   6225
      Picture         =   "FrmListaEdita.frx":2CE0
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Ingresa un nuevo registro en blanco"
      Top             =   5850
      Width           =   700
   End
   Begin VB.OptionButton OptEstado 
      BackColor       =   &H00000000&
      Caption         =   "Incripcion &Definitiva"
      ForeColor       =   &H00FFFFFF&
      Height          =   215
      Index           =   0
      Left            =   5850
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   7290
      Value           =   -1  'True
      Width           =   2190
   End
   Begin VB.OptionButton OptEstado 
      BackColor       =   &H00000000&
      Caption         =   "Inscripcion &Provicional"
      ForeColor       =   &H00FFFFFF&
      Height          =   215
      Index           =   1
      Left            =   5850
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   7470
      Width           =   2400
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   324
      Left            =   75
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   7485
      Width           =   630
   End
   Begin VB.TextBox TxtNumero 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2850
      MaxLength       =   150
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   7485
      Width           =   2895
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmListaEdita.frx":35AA
      Height          =   5745
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8325
      _ExtentX        =   14684
      _ExtentY        =   10134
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
   Begin MSComCtl2.DTPicker TxtFecha 
      Height          =   315
      Left            =   750
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   7485
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777215
      CalendarForeColor=   0
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "dd ' 'MMM'de' yyyy"
      Format          =   59441155
      CurrentDate     =   37180
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "&Distrito"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   6675
      TabIndex        =   29
      Tag             =   "No"
      Top             =   8025
      Width           =   795
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "&Provincia"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   3225
      TabIndex        =   28
      Tag             =   "No"
      Top             =   8025
      Width           =   990
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "&Region"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   150
      TabIndex        =   27
      Tag             =   "No"
      Top             =   8025
      Width           =   750
   End
   Begin VB.Label LblDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   7050
      TabIndex        =   26
      Tag             =   "Dato"
      Top             =   8325
      Width           =   2745
   End
   Begin VB.Label LblProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   3600
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   8325
      Width           =   3030
   End
   Begin VB.Label LblRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   600
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   8325
      Width           =   2580
   End
   Begin VB.Label LblIDDistrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDDistrito"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   8400
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   8025
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Label LblIDProvincia 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDProvincia"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   4875
      TabIndex        =   22
      Tag             =   "Dato"
      Top             =   8025
      Visible         =   0   'False
      Width           =   1230
   End
   Begin VB.Label LblIDRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDRegion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   1050
      TabIndex        =   21
      Tag             =   "Dato"
      Top             =   8025
      Visible         =   0   'False
      Width           =   990
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Tipo Lista"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   2295
      TabIndex        =   17
      Tag             =   "No"
      Top             =   5805
      Width           =   900
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDORGANIZACION"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4215
      TabIndex        =   15
      Top             =   6285
      Visible         =   0   'False
      Width           =   1680
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "N° Resolucion"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2850
      TabIndex        =   14
      Top             =   7260
      Width           =   2505
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Resolucion"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   750
      TabIndex        =   13
      Top             =   7260
      Width           =   1980
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   75
      TabIndex        =   12
      Top             =   7260
      Width           =   630
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BorderColor     =   &H00FFFFFF&
      Height          =   555
      Left            =   5775
      Top             =   7200
      Width           =   2505
   End
   Begin VB.Label LblTipo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "TIPO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4215
      TabIndex        =   11
      Top             =   6645
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label LblLocal 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LOCAL"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4215
      TabIndex        =   10
      Top             =   6990
      Visible         =   0   'False
      Width           =   615
   End
End
Attribute VB_Name = "FrmListadoLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private IDORGANIZACION As Integer, IDREGION As Integer, IDPROVINCIA As Integer, IDDISTRITO As Integer
Private Busca As String, TIPO As String
Private Sub Actualizar(sCriterio As String)

  If Rs2.State = adStateOpen Then Rs2.Close
  sSql = "SELECT Top 20 Lista.codigo AS codigo," & _
  "Lista.fecha AS fecha, Lista.numero AS numero, " & _
  "Lista.idorganizacion AS idorganizacion, Lista.tipo AS tipo, " & _
  "Region.nombre, Provincia.nombre, Distrito.nombre, Lista.inscripcion AS inscripcion " & _
  "FROM ((Lista LEFT JOIN Region ON Lista.idregion = Region.codigo) " & _
  "LEFT JOIN Provincia ON Lista.idprovincia = Provincia.codigo) " & _
  "LEFT JOIN Distrito ON Lista.iddistrito = Distrito.codigo " & _
  "WHERE Lista.idorganizacion = ? " & _
  "ORDER BY Lista.tipo, Region.nombre, Provincia.nombre, Distrito.nombre "
 
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  
  Call PGrid(Me, -1, 8)
  Call PGrid(Me, 4, 1000, "Ambito")
  Call PGrid(Me, 5, 1500, "Region")
  Call PGrid(Me, 6, 2000, "Provincia")
  Call PGrid(Me, 7, 2000, "Distrito")

 
End Sub

Private Sub CmdAceptar_Click()
    If Rs2.RecordCount = 0 Then MsgBox ("No hay Listas"): Exit Sub
    TLista.Pin = True
    TLista.IDORGANIZACION = "" & Trim(LblIDOrganizacion.Caption)
    TLista.IDLISTA = 0 & Rs2!CODIGO
    Unload Me
End Sub

Private Sub CmdBusca_Click()
         TIPO = ""
         Busca = ""
         If CboTipo.ListIndex > 0 Then
            TIPO = " AND TIPO = '" & Trim(CboTipo.Text) & "' "
         End If
         
         If Val(Trim(LblIDDistrito.Caption)) > 0 Then
            Busca = " AND Lista.idregion = ? AND Lista.idprovincia = ? AND Lista.iddistrito = ? ? "
            Busca = SQLParams(Busca, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Val(Trim(LblIDDistrito.Caption)), TIPO)
          ElseIf Val(Trim(LblIDProvincia.Caption)) > 0 Then
            Busca = " AND Lista.idregion = ? AND Lista.idprovincia = ?  ? "
            Busca = SQLParams(Busca, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), TIPO)
          ElseIf Val(Trim(LblIDRegion.Caption)) > 0 Then
            Busca = " AND Lista.idregion = ?  ? "
            Busca = SQLParams(Busca, Val(Trim(LblIDRegion.Caption)), TIPO)
         End If
         
         Call Actualizar(LblIDOrganizacion.Caption & Busca)
         If RsA.RecordCount = 0 Then
            MsgBox ("La Lista no Existe")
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

Private Sub CmdRevertir_Click()
  Unload Me
  TLista.Pin = False
End Sub



Private Sub Form_Load()
  CboTipo.AddItem "Todos"
  CboTipo.AddItem "Regional"
  CboTipo.AddItem "Provincial"
  CboTipo.AddItem "Distrital"
  CboTipo.ListIndex = 0
  Call Actualizar("" & TLista.IDORGANIZACION)
  LblIDOrganizacion.Caption = TLista.IDORGANIZACION
End Sub
