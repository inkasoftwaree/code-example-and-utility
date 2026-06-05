VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmElectos 
   BackColor       =   &H8000000A&
   BorderStyle     =   0  'None
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11250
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
   ScaleHeight     =   8400
   ScaleWidth      =   11250
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CmdLista 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1875
      MaskColor       =   &H00000000&
      Picture         =   "FrmElectoResultado.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   15
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   5910
      Width           =   30
   End
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1875
      MaskColor       =   &H00000000&
      Picture         =   "FrmElectoResultado.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   7035
      Width           =   30
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1875
      MaskColor       =   &H00000000&
      Picture         =   "FrmElectoResultado.frx":0294
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   6660
      Width           =   30
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1875
      MaskColor       =   &H00000000&
      Picture         =   "FrmElectoResultado.frx":03DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   6285
      Width           =   30
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "FrmElectoResultado.frx":0528
      Height          =   8295
      Left            =   6930
      TabIndex        =   0
      Top             =   0
      Width           =   6915
      _ExtentX        =   12197
      _ExtentY        =   14631
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13499390
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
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
         MarqueeStyle    =   4
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmElectoResultado.frx":053D
      Height          =   5835
      Left            =   540
      TabIndex        =   1
      Top             =   0
      Width           =   6315
      _ExtentX        =   11139
      _ExtentY        =   10292
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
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
         MarqueeStyle    =   4
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   600
      TabIndex        =   18
      Top             =   7560
      Width           =   6270
      _ExtentX        =   11060
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "electo"
            Object.ToolTipText     =   "Mostrar electos"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "activo"
            Object.ToolTipText     =   "Mostrar solo candidatos en vigencia"
            Style           =   2
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "noactivo"
            Object.ToolTipText     =   "Mostrar todos los candidatos"
            Style           =   2
            Value           =   1
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin VB.Image LblTitulo 
      Height          =   8340
      Left            =   0
      Picture         =   "FrmElectoResultado.frx":0552
      Top             =   0
      Width           =   570
   End
   Begin VB.Label LblIdLista 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "TIPOLISTA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   1875
      TabIndex        =   17
      Top             =   8250
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.Label LblLista 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   1860
      TabIndex        =   16
      Top             =   5880
      Width           =   1545
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&TIPO LISTA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   600
      TabIndex        =   14
      Top             =   5925
      Width           =   990
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&DISTRITO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   600
      TabIndex        =   13
      Tag             =   "No"
      Top             =   7125
      Width           =   960
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&PROVINCIA"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   600
      TabIndex        =   12
      Tag             =   "No"
      Top             =   6750
      Width           =   1080
   End
   Begin VB.Label LblDistrito 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   1845
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   7035
      Width           =   3075
   End
   Begin VB.Label LblProvincia 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   1845
      TabIndex        =   10
      Tag             =   "Dato"
      Top             =   6660
      Width           =   3045
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   1860
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   6285
      Width           =   3030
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
      Left            =   4200
      TabIndex        =   8
      Tag             =   "Dato"
      Top             =   8325
      Visible         =   0   'False
      Width           =   915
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
      Left            =   3075
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   8400
      Visible         =   0   'False
      Width           =   1095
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
      Left            =   2865
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   8160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label14 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&REGIÒN"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   600
      TabIndex        =   5
      Top             =   6300
      Width           =   735
   End
End
Attribute VB_Name = "FrmElectos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Integer, FECHA As String, NUMERO As Double, IDORGANIZACION As Double
Private TIPO As String, IDREGION As Double, IDPROVINCIA As Double, IDDISTRITO As Double
Private PROVICIONAL As Byte, TACHA As Byte
Private CRITERIOBUSCAR As String, Estado As Byte

Private Sub ActualizarElecto()
  Dim sCriterio As String, sVale As String
  If Barra.Buttons("activo").Value = tbrPressed Then
     sVale = " AND TipoEstadoElecto.activo = '1'"
  End If
  If Val(LblIdLista.Caption) = 1 Then
     sCriterio = " AND Lista.idtipo = '1' AND Ubigeo.ubiregion = '?' AND Lista.idproceso = '?' "
     sCriterio = SQLParams(sCriterio, Val(Trim(LblIDRegion.Caption)), Glo.idproceso)
    DataGrid2.Caption = "LISTA REGIONAL " & LblRegion.Caption
    ElseIf Val(LblIdLista.Caption) = 2 Then
     sCriterio = " AND Lista.idtipo = '2' AND Ubigeo.ubiregion = '?' AND Ubigeo.ubiprovincia = '?' AND Lista.idproceso = '?' "
     sCriterio = SQLParams(sCriterio, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Glo.idproceso)
     DataGrid2.Caption = "LISTA PROVINCIAL " & LblProvincia.Caption & " (" & LblRegion.Caption & ")"
    ElseIf Val(LblIdLista.Caption) = 3 Then
     sCriterio = " AND Lista.idtipo = '3' AND Ubigeo.ubiregion = '?' AND Ubigeo.ubiprovincia = '?' AND Ubigeo.ubidistrito = '?' AND Lista.idproceso = '?' "
     sCriterio = SQLParams(sCriterio, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Val(Trim(LblIDDistrito.Caption)), Glo.idproceso)
     DataGrid2.Caption = "LISTA DISTRITAL " & LblDistrito.Caption & " (" & LblProvincia.Caption & "-" & LblRegion.Caption & ")"
End If

    sSql = "SELECT Candidato.codigo AS codigo, Candidato.idorganizacion AS idorganizacion, " & _
    "Candidato.numeroelecto as N, TipoCandidato.nombre AS Tipo, " & _
    "Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombrecompleto, " & _
    "Candidato.le AS le, Provincia.provincia AS Provincia, TipoEstadoElecto.nombre AS ESTADO,  " & _
    "Organizacion.denominacion AS ORGANIZACION_POLITICA, Candidato.observacionelecto AS OBSERVACIÓN " & _
    "FROM Candidato LEFT JOIN Ubigeo AS Provincia ON Candidato.ubigeo = Provincia.ubigeo " & _
    "LEFT JOIN Lista ON Candidato.idlista = Lista.codigo " & _
    "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
    "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
    "LEFT JOIN TipoCandidato ON Candidato.idtipoelecto = TipoCandidato.codigo " & _
    "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
    "LEFT JOIN TipoEstadoElecto ON Candidato.idestadoelecto = TipoEstadoElecto.codigo " & _
    "WHERE Candidato.electo = '1' AND Clase.le = '1' " & sVale & sCriterio & _
    "ORDER BY Candidato.numeroelecto "
      
    PConsulta 2, sSql
    
    Set DataGrid2.DataSource = Rs2
      
    DataGrid2.Columns(0).Width = 0
    DataGrid2.Columns(1).Width = 0
    DataGrid2.Columns(2).Width = 350
    DataGrid2.Columns(3).Width = 1400
    DataGrid2.Columns(3).Locked = True
    DataGrid2.Columns(4).Caption = "APELLIDOS NOMBRES"
    DataGrid2.Columns(4).Width = 3500
    DataGrid2.Columns(4).Locked = True
    DataGrid2.Columns(5).Width = 0
    DataGrid2.Columns(5).Locked = True
    
    DataGrid2.Columns(6).Caption = "PROVINCIA"
    DataGrid2.Columns(6).Width = 1400
    DataGrid2.Columns(6).Locked = True

    DataGrid2.Columns(7).Width = 1300
    DataGrid2.Columns(7).Locked = True
    DataGrid2.Columns(7).Button = True
    
    DataGrid2.Columns(8).Width = 5000
    DataGrid2.Columns(8).Locked = True
    DataGrid2.Columns(9).Width = 6000

End Sub




Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
 Select Case Button.Key
        Case "electo"
               If Grabar = 2 Then Exit Sub
               If Rs1.State = adStateClosed Then Exit Sub
               If Rs1.RecordCount = 0 Then Exit Sub
               TLista.IDLISTA = 0 & Rs1!IDLISTA
               FrmChequear.Show vbModal
               Call ActualizarElecto
        Case "activo":
              Call ActualizarElecto
        Case "noactivo":
              Call ActualizarElecto
        Case "sale":
             Unload Me
             Set FrmElectos = Nothing
    End Select
End Sub



Private Sub Actualizar(Optional sSaltar As Boolean = False)
 Dim UBIGEO As String * 6
   If sSaltar = True Then GoTo 10:

      If Val(LblIdLista.Caption) = 1 Then
           UBIGEO = String(2 - Len(Trim(LblIDRegion.Caption)), "0") & "0000"
           
            If RsC.State = adStateOpen Then RsC.Close
            sSql = "SELECT codigo FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
            "WHERE Lista.estado= '2' AND Lista.idorganizacion = '2267' " & _
            "AND Lista.idtipo = '1' AND Ubigeo.ubiregion = '?' AND Lista.idproceso = '?'"
            RsC.Source = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Glo.idproceso)
            RsC.Open
            
            If RsC.RecordCount = 0 Then
               sSql = "INSERT INTO Lista (idtipo, estado, idorganizacion, ubigeo, idproceso) VALUES ('1','2','2267','?','?') "
               Cmd.CommandText = SQLParams(sSql, UBIGEO, Glo.idproceso)
               Cmd.Execute
            End If
            RsC.Close
                  
            If RsC.State = adStateOpen Then RsC.Close
            sSql = "SELECT codigo FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
            "WHERE Lista.estado= '2' AND Lista.idorganizacion = '2268' " & _
            "AND Lista.idtipo = '1' AND Ubigeo.ubiregion = '?' AND Lista.idproceso = '?' "
            RsC.Source = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Glo.idproceso)
            RsC.Open
            
            If RsC.RecordCount = 0 Then
               sSql = "INSERT INTO Lista (idtipo, estado, idorganizacion, ubigeo, idproceso) VALUES ('1','2','2268','?','?') "
               Cmd.CommandText = SQLParams(sSql, UBIGEO, Glo.idproceso)
               Cmd.Execute
            End If
            RsC.Close
      
       sSql = " SELECT Lista.codigo AS idlista, TipoOrganizacion.nombre AS tipo, " & _
       "Organizacion.denominacion AS DENOMINACIÓN, Lista.Voto AS VOTOS " & _
       "FROM Lista LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
       "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
       "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
       "WHERE (Lista.estado = '1' OR Lista.estado = '2') AND Lista.idtipo = '1' " & _
       "AND Ubigeo.ubiregion = '?' AND Lista.idproceso = '?' ORDER BY Lista.voto DESC, Organizacion.denominacion "
       sSql = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Glo.idproceso)
              
      ElseIf Val(LblIdLista.Caption) = 2 Then
        UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
        String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & "00"
         
        If RsC.State = adStateOpen Then RsC.Close
        sSql = "SELECT codigo FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
        "WHERE Lista.estado= '2' AND Lista.idorganizacion = '2267' " & _
        "AND Lista.idtipo = '2' AND Ubigeo.ubiregion = '?' AND Ubigeo.ubiprovincia = '?' AND Lista.idproceso = '?'"
        RsC.Source = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Glo.idproceso)
        RsC.Open
        If RsC.RecordCount = 0 Then
           sSql = "INSERT INTO Lista (idtipo,estado,idorganizacion,ubigeo, idproceso) VALUES " & _
           "('2','2','2267','?','?') "
           Cmd.CommandText = SQLParams(sSql, UBIGEO, Glo.idproceso)
           Cmd.Execute
        End If
        RsC.Close
        
        If RsC.State = adStateOpen Then RsC.Close
        sSql = "SELECT codigo FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
        "WHERE Lista.estado= '2' AND Lista.idorganizacion = '2268' " & _
        "AND Lista.idtipo = '2' AND Ubigeo.ubiregion = '?' AND Ubigeo.ubiprovincia = '?' AND idproceso = '?'"
        RsC.Source = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Glo.idproceso)
        RsC.Open
        If RsC.RecordCount = 0 Then
           sSql = "INSERT INTO Lista (idtipo,estado,idorganizacion,ubigeo,idproceso) VALUES " & _
           "('2','2','2268','?','?') "
           Cmd.CommandText = SQLParams(sSql, UBIGEO, Glo.idproceso)
           Cmd.Execute
        End If
        RsC.Close
      
       sSql = " SELECT Lista.codigo AS idlista, TipoOrganizacion.nombre AS tipo, " & _
       "Organizacion.denominacion AS DENOMINACIÓN, Lista.Voto AS VOTOS " & _
       "FROM Lista LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
       "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
       "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
       "WHERE (Lista.estado = '1' OR Lista.estado = '2') AND Lista.idtipo = '2' " & _
       "AND Ubigeo.ubiregion = '?' AND Ubigeo.ubiprovincia = '?' AND Lista.idproceso = '?' ORDER BY Lista.voto DESC, " & _
       "Organizacion.denominacion "
       sSql = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Glo.idproceso)
       
      ElseIf Val(LblIdLista.Caption) = 3 Then
      
       UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
       String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
       String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)
 
      
        If RsC.State = adStateOpen Then RsC.Close
        sSql = "SELECT codigo FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
        "WHERE Lista.estado= '2' AND Lista.idorganizacion = '2267' " & _
        "AND Lista.idtipo = '3' AND Ubigeo.ubiregion = '?' AND " & _
        "Ubigeo.ubiprovincia = '?' AND Ubigeo.ubidistrito = '?' AND Lista.idproceso = '?'"
        RsC.Source = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), _
        Val(Trim(LblIDDistrito.Caption)), Glo.idproceso)
        RsC.Open
        If RsC.RecordCount = 0 Then
           sSql = "INSERT INTO Lista (idtipo, estado, idorganizacion, ubigeo, idproceso) VALUES " & _
           "('3','2','2267','?','?') "
           Cmd.CommandText = SQLParams(sSql, UBIGEO, Glo.idproceso)
           Cmd.Execute
        End If
        RsC.Close
        
        If RsC.State = adStateOpen Then RsC.Close
        sSql = "SELECT codigo FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
        "WHERE Lista.estado= '2' AND Lista.idorganizacion = '2268' " & _
        "AND Lista.idtipo = '3' AND Ubigeo.ubiregion = '?' AND " & _
        "Ubigeo.ubiprovincia = '?' AND Ubigeo.ubidistrito = '?' AND Lista.idproceso = '?' "
        RsC.Source = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), _
        Val(Trim(LblIDDistrito.Caption)), Glo.idproceso)
        RsC.Open
        If RsC.RecordCount = 0 Then
           sSql = "INSERT INTO Lista (idtipo,estado,idorganizacion,ubigeo,idproceso) VALUES " & _
           "('3','2','2268','?','?') "
           Cmd.CommandText = SQLParams(sSql, UBIGEO, Glo.idproceso)
           Cmd.Execute
        End If
        RsC.Close

       sSql = " SELECT Lista.codigo AS idlista, TipoOrganizacion.nombre AS tipo, " & _
       "Organizacion.denominacion AS DENOMINACIÓN, Lista.Voto AS VOTOS " & _
       "FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
       "LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
       "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
       "WHERE Lista.codigo <> 0  AND Lista.idtipo = '3' AND (Lista.estado = '1' OR Lista.estado = '2') " & _
       "AND Ubigeo.ubiregion = '?' AND Ubigeo.ubiprovincia = '?'  AND Ubigeo.ubidistrito = '?' " & _
       "AND Lista.idproceso ='?' ORDER BY Lista.voto DESC, Organizacion.denominacion "
       sSql = SQLParams(sSql, Val(Trim(LblIDRegion.Caption)), Val(Trim(LblIDProvincia.Caption)), Val(Trim(LblIDDistrito.Caption)), Glo.idproceso)

     End If
       
       
     On Error Resume Next
     If Rs1.State = adStateOpen Then Rs1.Close
     Rs1.CursorType = adOpenDynamic
     Rs1.LockType = adLockOptimistic
      
     Rs1.Source = sSql
     Rs1.Open
     
     Set DataGrid1.DataSource = Rs1
     DataGrid1.Columns(0).Width = 0
     DataGrid1.Columns(1).Width = 0
     DataGrid1.Columns(2).Width = 4800
     DataGrid1.Columns(2).Locked = True
     DataGrid1.Columns(3).Width = 1100
     DataGrid1.Caption = "ORGANIZACIONES POLITCAS"
     

        
     If Rs1.RecordCount = 0 Then
        If Rs2.State = adStateOpen Then Rs2.Close
        Exit Sub
     End If
        
10:
     
     On Error GoTo 0
  






End Sub



Private Sub CmdLista_Click()
  TConsulta.Pin = False
  TConsulta.ID = 1
  LblRegion.Caption = ""
  LblIDRegion.Caption = ""
  LblProvincia.Caption = ""
  LblIDProvincia.Caption = ""
  LblDistrito.Caption = ""
  LblIDDistrito.Caption = ""
  TConsulta.NOMBRE = "TipoLista"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIdLista.Caption = TConsulta.ID
     LblLista.Caption = " " & TConsulta.NOMBRE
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
  
   If Val(LblIdLista.Caption) = 3 Then
     
     Call Actualizar
     Call ActualizarElecto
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
  End If

   If Val(LblIdLista.Caption) = 2 Then
     Call Actualizar
    Call ActualizarElecto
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
  End If
  
  If Val(LblIdLista.Caption) = 1 Then
     Call Actualizar
     Call ActualizarElecto
  End If
  
End Sub

Private Sub DataGrid1_Click()
  If Rs1.State = adStateClosed Then Exit Sub
  If Rs1.RecordCount = 0 Then Exit Sub
  Call Actualizar(True)
  
End Sub





Private Sub Form_Initialize()

  DataGrid1.Splits(0).Size = 650
  DataGrid1.Splits(0).AllowSizing = False
  DataGrid1.Splits(0).SizeMode = dbgExact
    

  Barra.ImageList = FrmPrincipal.Imagen48
 
  Barra.Buttons("electo").Image = "persona"
  Barra.Buttons("activo").Image = "si"
  Barra.Buttons("noactivo").Image = "no"
  Barra.Buttons("sale").Image = "sale"
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub



Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

  Call PConectaPadron(False)
  
  
  Call Cerrar
  
  If Rs1.State = adStateOpen Then Rs1.Close
  Rs1.CursorType = adOpenStatic
  Rs1.LockType = adLockReadOnly
  

  
  Grabar = 1
  
End Sub

Private Sub Form_Resize()
  Call PosicionarControles

End Sub





Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub



Private Sub LblLista_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdLista_Click
     ElseIf Button = 2 Then
       LblIdLista.Caption = 0
       LblLista.Caption = ""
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
Private Sub PosicionarControles()
  DataGrid1.Move LblTitulo.Width, 0
  DataGrid2.Move LblTitulo.Width + DataGrid1.Width, 0, Me.Width - (DataGrid1.Width + LblTitulo.Width), Me.Height - 500


      
End Sub


