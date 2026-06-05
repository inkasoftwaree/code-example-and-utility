VERSION 5.00
Begin VB.Form FrmChequear 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Candidatos Electos"
   ClientHeight    =   8595
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11070
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   11070
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.HScrollBar sc_horizontal 
      Height          =   330
      LargeChange     =   5
      Left            =   0
      Max             =   100
      TabIndex        =   22
      Top             =   7275
      Visible         =   0   'False
      Width           =   10680
   End
   Begin VB.CommandButton CmdEstado 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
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
      Left            =   1440
      MaskColor       =   &H00000000&
      Picture         =   "frmelecto.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   17
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   8100
      Width           =   30
   End
   Begin VB.CommandButton CmdSale 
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
      Height          =   750
      Left            =   750
      Picture         =   "frmelecto.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Salir del Formulario"
      Top             =   7725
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
      Left            =   90
      Picture         =   "frmelecto.frx":0E14
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Grabar registro"
      Top             =   7725
      Width           =   600
   End
   Begin VB.VScrollBar sc_vertical 
      Height          =   7005
      Left            =   10725
      TabIndex        =   2
      Top             =   300
      Width           =   300
   End
   Begin VB.PictureBox pic_AreaVisual 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      ForeColor       =   &H80000008&
      Height          =   6975
      Left            =   120
      ScaleHeight     =   6945
      ScaleWidth      =   10680
      TabIndex        =   1
      Top             =   240
      Width           =   10710
      Begin VB.Frame frm_AreaVirtual 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   20085
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   30000
         Begin VB.TextBox TxtObservacion 
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   360
            Index           =   0
            Left            =   8805
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   21
            Top             =   60
            Width           =   1845
         End
         Begin VB.TextBox TxtNumero 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   360
            Index           =   0
            Left            =   240
            MaxLength       =   2
            TabIndex        =   10
            Top             =   60
            Width           =   350
         End
         Begin VB.CheckBox ChkSeleccionar 
            BackColor       =   &H00000000&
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
            Height          =   315
            Left            =   10
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   8
            Top             =   60
            Width           =   240
         End
         Begin VB.CheckBox ChkActivo 
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00004080&
            Height          =   315
            Index           =   0
            Left            =   10
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   9
            Top             =   75
            Width           =   240
         End
         Begin VB.Label LblEstado 
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   360
            Index           =   0
            Left            =   7500
            TabIndex        =   16
            Top             =   60
            Width           =   1305
         End
         Begin VB.Label LblProvincia 
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   360
            Index           =   0
            Left            =   5600
            TabIndex        =   15
            Top             =   60
            Width           =   1905
         End
         Begin VB.Label LblCandidato 
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   360
            Index           =   0
            Left            =   2270
            TabIndex        =   14
            Top             =   60
            Width           =   3330
         End
         Begin VB.Label LblCargo 
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   360
            Index           =   0
            Left            =   580
            TabIndex        =   13
            Top             =   60
            Width           =   1680
         End
      End
   End
   Begin VB.Label LblTitulo 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LISTA DE CANDIDATOS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11040
   End
   Begin VB.Label LblIDEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDEstado"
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
      Left            =   3975
      TabIndex        =   20
      Tag             =   "Dato"
      Top             =   7950
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&ESTADO POR DEFECTO"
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
      TabIndex        =   19
      Tag             =   "No"
      Top             =   7800
      Width           =   2265
   End
   Begin VB.Label LblEstadoo 
      BackColor       =   &H00000000&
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
      Left            =   1440
      TabIndex        =   18
      Tag             =   "Dato"
      Top             =   8100
      Width           =   2445
   End
   Begin VB.Label LblIDLista 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDLISTA"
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
      Left            =   6975
      TabIndex        =   6
      Top             =   7725
      Visible         =   0   'False
      Width           =   735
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
      Left            =   8175
      TabIndex        =   5
      Top             =   7725
      Visible         =   0   'False
      Width           =   1680
   End
   Begin VB.Label LblIDRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDREGION"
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
      Left            =   6975
      TabIndex        =   4
      Top             =   8175
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.Label LblRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "REGION"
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
      Left            =   9150
      TabIndex        =   3
      Top             =   8175
      Visible         =   0   'False
      Width           =   735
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
      Left            =   7200
      TabIndex        =   0
      Top             =   5250
      Visible         =   0   'False
      Width           =   450
   End
End
Attribute VB_Name = "FrmChequear"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Codigo As Double, ELECTO As Byte, NUMEROELECTO As Integer, IDTIPOELECTO As Integer
Private sIndex As Integer, Estado As Byte, IDLISTA As Integer, sIndexEstado As Integer
Private J As Integer, IDESTADOELECTO As Integer, OBSERVACION As String

Private Sub ChkActivo_Click(Index As Integer)

    If Estado = 0 Then Exit Sub
    If ChkActivo(Index).Value = 1 Then
    
       TxtNumero(Index).Locked = False
       TxtNumero(Index).BackColor = Trim(LblEstadoo.Tag)
       LblCargo(Index).BackColor = Trim(LblEstadoo.Tag)
       LblCandidato(Index).BackColor = Trim(LblEstadoo.Tag)
       LblProvincia(Index).BackColor = Trim(LblEstadoo.Tag)
       LblEstado(Index).BackColor = Trim(LblEstadoo.Tag)
       
       LblEstado(Index).Caption = " " & Trim(LblEstadoo.Caption)
       LblEstado(Index).Tag = Val(Trim(LblIDEstado.Caption))
       
       TxtObservacion(Index).BackColor = Trim(LblEstadoo.Tag)
       TxtObservacion(Index).Locked = False
       
      ElseIf ChkActivo(Index).Value = 0 Then
       If Trim(TxtObservacion(Index).Text) <> "" Then
          Resp = MsgBox("Se Perderan todo los datos esta seguro de actualzar SI/NO", vbYesNo)
          If Resp = vbNo Then
             ChkActivo(Index).Value = 1
             Exit Sub
          End If
       End If
       
       TxtNumero(Index).Locked = True
       TxtNumero(Index).BackColor = &H0&
       LblCargo(Index).BackColor = &H0&
       LblCandidato(Index).BackColor = &H0&
       LblProvincia(Index).BackColor = &H0&
       
       LblEstado(Index).BackColor = &H0&
       LblEstado(Index).Caption = ""
       LblEstado(Index).Tag = ""
       
       TxtObservacion(Index).BackColor = &H0&
       TxtObservacion(Index).Locked = True
    End If

End Sub


Private Sub ChkSeleccionar_Click()


For i = 1 To ChkActivo.Count - 1
    If ChkSeleccionar.Value = 1 Then
       ChkActivo(i).Value = 1
      ElseIf ChkSeleccionar.Value = 0 Then
       ChkActivo(i).Value = 0
    End If
Next i

End Sub



Private Sub CmdEstado_Click()
  TConsulta.Pin = False
  TConsulta.Nombre = "TipoEstadoElecto"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDEstado.Caption = TConsulta.ID
     LblEstadoo.Caption = TConsulta.Nombre
     PEjecuta SQLParams("UPDATE Entidad SET idestadoelecto = '?'", TConsulta.ID)
     Glo.IDESTADOELECTO = TConsulta.ID
     Glo.ESTADOELECTO = " " & TConsulta.Nombre
     PConsulta 0, SQLParams("SELECT color FROM TipoEstadoElecto WHERE codigo = '?'", TConsulta.ID)
     If RsC.RecordCount <> 0 Then
        LblEstadoo.Tag = "" & RsC!COLOR
        LblEstadoo.BackColor = "" & RsC!COLOR
     End If
  End If
End Sub

Private Sub CmdGrabar_Click()

    IDLISTA = Val(Trim(LblIdLista.Caption))
  
    sSql = "UPDATE Candidato SET electo = NULL, numeroelecto = NULL, idtipoelecto = NULL, " & _
    "idestadoelecto = NULL, observacionelecto = NULL WHERE idlista = ? "
    cmd.CommandText = SQLParams(sSql, IDLISTA)
    cmd.Execute
  
    For i = 1 To ChkActivo.Count - 1
        If ChkActivo(i).Value = 1 Then
            NUMEROELECTO = Val(Trim(TxtNumero(i).Text))
            IDTIPOELECTO = Val(Trim(LblCargo(i).Tag))
            IDESTADOELECTO = Val(Trim(LblEstado(i).Tag))
            OBSERVACION = UCase(PCaracter(Trim(TxtObservacion(i).Text)))
            Codigo = Val(Trim(ChkActivo(i).Tag))
      
            sSql = "UPDATE Candidato SET electo = '1', numeroelecto = '?', idtipoelecto = '?', " & _
            "idestadoelecto = '?', observacionelecto = '?' WHERE codigo = ? "
            cmd.CommandText = SQLParams(sSql, NUMEROELECTO, IDTIPOELECTO, IDESTADOELECTO, OBSERVACION, Codigo)
            cmd.Execute
        End If
    Next i
    Unload Me
      
End Sub

Private Sub CmdSale_Click()
  Unload Me
End Sub

Private Sub Form_Load()
  Estado = 0
  

  Call Actualizar(" WHERE Candidato.idlista = " & TLista.IDLISTA)
  LblIDOrganizacion.Caption = TLista.IDORGANIZACION
  LblIdLista.Caption = TLista.IDLISTA
  LblTipo.Caption = TLista.TIPO
  If TLista.TIPO = "Regional" Then
     LblIDRegion.Caption = TLista.IDREGION
     LblRegion = TLista.REGION
  End If
 Estado = 1
 
'//Configura Scroll
With sc_vertical
.Min = 0
.SmallChange = 90
.LargeChange = 300
.ZOrder 0
End With

With sc_horizontal
.Min = 0
.SmallChange = 500
.LargeChange = 3000
.ZOrder 0
End With

PConsulta 0, "SELECT codigo, nombre, color FROM TipoEstadoElecto WHERE activo = '1'"
If RsC.RecordCount <> 0 Then
  LblEstadoo.Tag = "" & RsC!COLOR
  LblEstadoo.Caption = "" & RsC!Nombre
  LblIDEstado.Caption = "" & RsC!Codigo
  LblEstadoo.BackColor = "" & RsC!COLOR
End If

'picGrafico.ScaleMode = vbPixels

End Sub

Private Sub Form_Resize()
  Call PosicionarControles

End Sub


Private Sub Actualizar(Optional sCriterio As String = "")
    
   If RsA.State = adStateOpen Then RsA.Close
          
   sSql = "SELECT Candidato.codigo AS codigo, Candidato.idorganizacion AS idorganizacion, " & _
   "Candidato.numero AS N, Candidato.idtipo AS idTipo, CargoCandidato.nombre AS cargocandidato, " & _
   "Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombrecompleto, " & _
   "Candidato.le AS le, Clase.nombre AS Estado, Ubigeo.provincia AS Provincia, " & _
   "Ubigeo.ubiprovincia AS idprovincia, Candidato.idestado AS idestado, " & _
   "Candidato.observacion AS observacion, Candidato.electo AS Activo, candidato.numeroelecto AS NE, " & _
   "CargoElecto.nombre AS cargoelecto, Candidato.idtipoelecto AS idtipoelecto, " & _
   "TipoEstadoElecto.nombre AS TipoEstadoElecto, Candidato.idestadoelecto AS idestadoelecto, " & _
   "TipoEstadoElecto.color AS color, Candidato.observacionelecto AS observacion " & _
   "FROM Candidato LEFT JOIN Ubigeo ON Candidato.ubigeo = Ubigeo.ubigeo " & _
   "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
   "LEFT JOIN TipoEstadoElecto ON Candidato.idestadoelecto = TipoEstadoElecto.codigo " & _
   "LEFT JOIN TipoCandidato AS CargoElecto ON Candidato.idtipoelecto = CargoElecto.codigo " & _
   "LEFT JOIN TipoCandidato AS CargoCandidato ON Candidato.idtipo = CargoCandidato.codigo ? " & _
   "AND Clase.le = '1' OR Clase.le = '10' ORDER BY Candidato.numero"
      
   RsA.Source = SQLParams(sSql, sCriterio)
   RsA.Open
      
    
   If RsA.RecordCount <> 0 Then
   RsA.MoveFirst
      For i = 0 To RsA.RecordCount - 1
      
        Load ChkActivo(i + 1)
        With ChkActivo(i + 1)
            .Top = ChkActivo(i).Top + 390
            If IsNull(RsA!ACTIVO) Or RsA!ACTIVO = "0" Then
               .Value = 0
              ElseIf RsA!ACTIVO = "1" Then
               .Value = 1
            End If
               
            .Tag = "" & RsA!Codigo
            .Visible = True
        End With
        
        Load TxtNumero(i + 1)
        With TxtNumero(i + 1)
            .Top = TxtNumero(i).Top + 390
            If IsNull(RsA!ne) Then
               .Text = "" & RsA!N
              ElseIf Not IsNull(RsA!ne) Then
               .Text = "" & RsA!ne
            End If
            .Locked = False
            .Visible = True
        End With
        
        Load LblCargo(i + 1)
        With LblCargo(i + 1)
            .Top = LblCargo(i).Top + 390
            If IsNull(RsA!IDTIPOELECTO) Then
               .Tag = "" & RsA!IDTIPO
               .Caption = " " & RsA!CargoCandidato
              ElseIf Not IsNull(RsA!IDTIPOELECTO) Then
               .Tag = "" & RsA!IDTIPOELECTO
               .Caption = " " & RsA!cargoelecto
            End If
            .Visible = True
        End With
        
        Load LblCandidato(i + 1)
        With LblCandidato(i + 1)
            .Top = LblCandidato(i).Top + 390
            .Caption = " " & RsA!nombrecompleto
            .Visible = True
        End With
        
        Load LblProvincia(i + 1)
        With LblProvincia(i + 1)
            .Top = LblProvincia(i).Top + 390
            .Caption = " " & RsA!PROVINCIA
            .Visible = True
        End With
 
        Load LblEstado(i + 1)
        With LblEstado(i + 1)
            .Top = LblEstado(i).Top + 390
            .Caption = " " & RsA!tipoestadoelecto
            .Tag = "" & RsA!IDESTADOELECTO
            .Visible = True
        End With
 
        Load TxtObservacion(i + 1)
        With TxtObservacion(i + 1)
            .Top = TxtObservacion(i).Top + 390
            .Text = " " & RsA!OBSERVACION
            .Locked = False
            .Visible = True
        End With
 
 
    If ChkActivo(i + 1).Value = 1 Then
       TxtNumero(i + 1).Locked = False
            
       TxtNumero(i + 1).BackColor = RsA!COLOR
       LblCargo(i + 1).BackColor = RsA!COLOR
       LblCandidato(i + 1).BackColor = RsA!COLOR
       LblProvincia(i + 1).BackColor = RsA!COLOR
       LblEstado(i + 1).BackColor = RsA!COLOR
       TxtObservacion(i + 1).BackColor = RsA!COLOR
     End If
        
        RsA.MoveNext
       
   
     Next i
   End If
    
   ChkActivo(0).Visible = False
   TxtNumero(0).Text = "Nro"
   TxtNumero(0).Font.Bold = True
   TxtNumero(0).Locked = True
   TxtNumero(0).Appearance = 0
   LblCargo(0).Caption = "CARGO"
   LblCargo(0).Font.Bold = True
   LblCargo(0).Appearance = 0
   LblCargo(0).BackColor = vbBlack
   LblCargo(0).ForeColor = vbWhite
   LblCandidato(0).Caption = "NOMBRE COMPLETO"
   LblCandidato(0).Font.Bold = True
   LblCandidato(0).Appearance = 0
   LblCandidato(0).BackColor = vbBlack
   LblCandidato(0).ForeColor = vbWhite
   LblProvincia(0).Caption = "PROVINCIA"
   LblProvincia(0).Font.Bold = True
   LblProvincia(0).Appearance = 0
   LblProvincia(0).BackColor = vbBlack
   LblProvincia(0).ForeColor = vbWhite
   LblEstado(0).Caption = "ESTADO"
   LblEstado(0).Font.Bold = True
   LblEstado(0).Appearance = 0
   LblEstado(0).BackColor = vbBlack
   LblEstado(0).ForeColor = vbWhite
   TxtObservacion(0).Text = "OBSERVACIÓN"
   TxtObservacion(0).Font.Bold = True
   TxtObservacion(0).Appearance = 0
   TxtObservacion(0).Locked = True
   
End Sub

Private Sub PosicionarControles()
   Dim SCrollMax
   
   frm_AreaVirtual.Move 0, 0
    
   pic_AreaVisual.Move 0, 0 + LblTitulo.Height, Me.Width - sc_vertical.Width - 100, Me.Height - 1800
    
   
   If Not WindowState = vbMinimized Then
      On Error Resume Next
            
         '//Ajusta area visual al formulario
        
            
         '//Ajusta barra Scroll al formulario
         With sc_vertical
             .Height = pic_AreaVisual.Height
             .Left = pic_AreaVisual.Left + pic_AreaVisual.Width

            
             '//Ajustar Scroll a nueva area
             SCrollMax = frm_AreaVirtual.Height - pic_AreaVisual.Height
             If SCrollMax > 0 Then
                .Max = SCrollMax
                .Enabled = True
               Else
                .Value = 0
                .Enabled = False
             End If
         End With
         
         
         With sc_horizontal
             .Width = pic_AreaVisual.Width
             .Left = 0
             .Top = pic_AreaVisual.Top + pic_AreaVisual.Height
'9999
             '//Ajustar Scroll a nueva area
             SCrollMax = frm_AreaVirtual.Width - pic_AreaVisual.Width
             If SCrollMax > 0 Then
                .Max = SCrollMax
                .Enabled = True
               Else
                .Value = 0
                .Enabled = False
             End If
         End With
         
              
         pic_AreaVisual.SetFocus
         
      End If
  
 

End Sub





Private Sub LblEstado_DblClick(Index As Integer)
  If ChkActivo(Index).Value = 0 Then Exit Sub
  TConsulta.Pin = False
  TConsulta.Nombre = "TipoEstadoElecto"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblEstado(Index).Caption = TConsulta.Nombre
     LblEstado(Index).Tag = TConsulta.ID
     
     PConsulta 0, SQLParams("SELECT color FROM TipoEstadoElecto WHERE codigo = '?'", TConsulta.ID)
     If RsC.RecordCount <> 0 Then
        TxtNumero(Index).BackColor = RsC!COLOR
        LblCargo(Index).BackColor = RsC!COLOR
        LblCandidato(Index).BackColor = RsC!COLOR
        LblProvincia(Index).BackColor = RsC!COLOR
        LblEstado(Index).BackColor = RsC!COLOR
        TxtObservacion(Index).BackColor = RsC!COLOR
     End If
     
  End If
  
End Sub

Private Sub LblEstadoo_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     If Button = 1 Then
       CmdEstado_Click
    End If
End Sub

Private Sub sc_horizontal_Change()
 frm_AreaVirtual.Left = -sc_horizontal.Value
End Sub

Private Sub sc_vertical_Change()
 frm_AreaVirtual.Top = -sc_vertical.Value
End Sub

Private Sub LblCargo_DblClick(Index As Integer)
  If ChkActivo(Index).Value = 0 Then Exit Sub
  TConsulta.Pin = False
  TConsulta.Nombre = "Cargo"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblCargo(Index).Caption = TConsulta.Nombre
     LblCargo(Index).Tag = TConsulta.ID
  End If
End Sub


Private Sub TxtNumero_KeyPress(Index As Integer, KeyAscii As Integer)
 KeyAscii = FNum(KeyAscii)
End Sub
