VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmBuscaOrganizacion 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7215
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11910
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
   Icon            =   "FrmBuscaOrganizacion.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7215
   ScaleWidth      =   11910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSale 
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
      Left            =   11160
      Picture         =   "FrmBuscaOrganizacion.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Salir del Formulario"
      Top             =   135
      Width           =   600
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   10470
      Picture         =   "FrmBuscaOrganizacion.frx":0CD6
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Aceptar"
      Top             =   135
      Width           =   600
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   2625
      MaxLength       =   200
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   375
      Width           =   6360
   End
   Begin VB.ComboBox CboTipo 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      ItemData        =   "FrmBuscaOrganizacion.frx":19A0
      Left            =   150
      List            =   "FrmBuscaOrganizacion.frx":19A2
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   375
      Width           =   2385
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmBuscaOrganizacion.frx":19A4
      Height          =   6285
      Left            =   0
      TabIndex        =   4
      Top             =   900
      Width           =   11910
      _ExtentX        =   21008
      _ExtentY        =   11086
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   15329769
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
      Caption         =   "Organizaciones Politicas"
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
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   150
      TabIndex        =   0
      Tag             =   "No"
      Top             =   75
      Width           =   465
   End
   Begin VB.Label LblDenominacionE 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Denominacion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   2625
      TabIndex        =   2
      Tag             =   "No"
      Top             =   75
      Width           =   1575
   End
End
Attribute VB_Name = "FrmBuscaOrganizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Estado As Byte


Private Sub PBuscar()
    Dim Buscar As String
    Buscar = ""
    If CboTipo.ListIndex > 0 Then
       Buscar = " AND Organizacion.idtipo = '" & Trim(CboTipo.ItemData(CboTipo.ListIndex)) & "' "
    End If
    
    If Trim(TxtNombre.Text) <> "" Then
       Buscar = Buscar & " AND Organizacion.denominacion LIKE '%" & TxtNombre.Text & "%' "
    End If

     
    If RsB.State = adStateOpen Then RsB.Close
    sSql = "SELECT TOP 50 Organizacion.codigo AS codigo, " & _
    "TipoOrganizacion.Nombre AS tipo, Organizacion.denominacion AS denominacion, " & _
    "Ubigeo.region AS Region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
    "Ubigeo.ubiregion as idregion, Ubigeo.ubiprovincia as idprovincia, " & _
    "Ubigeo.ubidistrito as iddistrito, Organizacion.idtipo AS idtipo " & _
    "FROM Organizacion LEFT JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
    "WHERE Organizacion.estado = '1' ? ORDER BY TipoOrganizacion.nombre, Organizacion.denominacion"
    RsB.Source = SQLParams(sSql, Buscar)
    RsB.Open
    Set DataGrid1.DataSource = RsB
     
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Caption = "Tipo O.P."
    DataGrid1.Columns(1).Width = 2000
    DataGrid1.Columns(2).Caption = "Denominacion"
    DataGrid1.Columns(2).Width = 6500
    DataGrid1.Columns(3).Caption = "Region"
    DataGrid1.Columns(3).Width = 1700
    DataGrid1.Columns(4).Caption = "Provincia"
    DataGrid1.Columns(4).Width = 1700
    DataGrid1.Columns(5).Caption = "Distrito"
    DataGrid1.Columns(5).Width = 1700

    DataGrid1.Columns(6).Width = 0
    DataGrid1.Columns(7).Width = 0
    DataGrid1.Columns(8).Width = 0
    DataGrid1.Columns(9).Width = 0
    
End Sub



Private Sub CboTipo_Click()
  If Estado = 0 Then Exit Sub
  Call PBuscar
  If TxtNombre.Visible = True Then TxtNombre.SetFocus
End Sub
Private Sub CmdAceptar_Click()
  
  TOrganizacion.Pin = True
  TOrganizacion.IDTIPO = 0
  TOrganizacion.TIPO = ""
  TOrganizacion.IDREGION = 0
  TOrganizacion.REGION = ""
  TOrganizacion.IDPROVINCIA = 0
  TOrganizacion.PROVINCIA = ""
  TOrganizacion.IDDISTRITO = 0
  TOrganizacion.DISTRITO = ""

  If Glo.CONSULTA = "Organizacion" Then
     
     If RsB.State = adStateClosed Then MsgBox ("No se hizo ninuguna consulta"): TxtNombre.SetFocus: Exit Sub
     If RsB.RecordCount = 0 Then MsgBox ("No hay registros"): TxtNombre.SetFocus: Exit Sub
     
     TOrganizacion.CODIGO = 0 & RsB!CODIGO
     TOrganizacion.IDTIPO = 0 & RsB!IDTIPO
     TOrganizacion.TIPO = "" & RsB!TIPO
     TOrganizacion.DENOMINACION = "" & RsB!DENOMINACION
     TOrganizacion.IDREGION = 0 & RsB!IDREGION
     TOrganizacion.IDPROVINCIA = 0 & RsB!IDPROVINCIA
     TOrganizacion.IDDISTRITO = 0 & RsB!IDDISTRITO
     TOrganizacion.REGION = "" & RsB!REGION
     TOrganizacion.PROVINCIA = "" & RsB!PROVINCIA
     TOrganizacion.DISTRITO = "" & RsB!DISTRITO
     
  End If

  Unload Me
  
End Sub
Private Sub CmdSale_Click()
  TOrganizacion.Pin = False
  Unload Me
End Sub





Private Sub DataGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
     CmdAceptar.SetFocus
  End If
  
End Sub


Private Sub Form_Activate()
If TxtNombre.Visible = True Then TxtNombre.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
  CboTipo.AddItem "TODOS"
  Call PLlenaComboOrganizacion(CboTipo)
  If CboTipo.ListCount <> 0 Then CboTipo.ListIndex = 0
  
  Estado = 0


  
  If Glo.CONSULTA = "Organizacion" Then

    ElseIf Glo.CONSULTA = "Resumen" Then
     Me.Height = 765
     TxtNombre.Visible = False
     LblDenominacionE.Visible = False
  End If
   
  Estado = 1
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If RsC.State = adStateOpen Then RsC.Close
  If RsB.State = adStateOpen Then RsB.Close
End Sub







Private Sub Form_Resize()
   Call PDibujaBorde(Me, 2)
End Sub

Private Sub TxtNombre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
       Call PBuscar
     End If
  
End Sub

