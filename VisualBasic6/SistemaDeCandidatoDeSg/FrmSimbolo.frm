VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmSimbolo 
   BackColor       =   &H00000000&
   Caption         =   "Form1"
   ClientHeight    =   7815
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   ScaleHeight     =   7815
   ScaleWidth      =   12015
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.OptionButton OptO 
      BackColor       =   &H00000000&
      Caption         =   "Ordenar por &Distrito"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   6300
      TabIndex        =   16
      Top             =   1275
      Width           =   3135
   End
   Begin VB.OptionButton OptO 
      BackColor       =   &H00000000&
      Caption         =   "Ordenar por &Provincia"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   6300
      TabIndex        =   15
      Top             =   1050
      Width           =   2535
   End
   Begin VB.OptionButton OptO 
      BackColor       =   &H00000000&
      Caption         =   "Ordenar por &Region"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Index           =   0
      Left            =   6300
      TabIndex        =   14
      Top             =   825
      Width           =   2610
   End
   Begin VB.CommandButton CmdJurado 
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
      Left            =   75
      Picture         =   "FrmSimbolo.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
      Top             =   1125
      Width           =   400
   End
   Begin VB.CommandButton CmdUbicacion 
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
      Left            =   75
      Picture         =   "FrmSimbolo.frx":076A
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
      Top             =   375
      Width           =   400
   End
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Salgo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   4800
      Picture         =   "FrmSimbolo.frx":0ED4
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sale del formulario"
      Top             =   825
      Width           =   700
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmSimbolo.frx":1B9E
      Height          =   6150
      Left            =   75
      TabIndex        =   0
      Top             =   1650
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   10848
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
   Begin VB.Label LblIDJurado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDJurado"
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
      Left            =   3150
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   825
      Visible         =   0   'False
      Width           =   990
   End
   Begin VB.Label LblJurado 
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
      Left            =   525
      TabIndex        =   12
      Tag             =   "Dato"
      Top             =   1125
      Width           =   3780
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Jurado Electoral Especial"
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
      Left            =   75
      TabIndex        =   11
      Tag             =   "No"
      Top             =   825
      Width           =   2715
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
      Left            =   4575
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   990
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
      Left            =   5775
      TabIndex        =   8
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   1230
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
      Left            =   7125
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   1035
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
      Left            =   525
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   375
      Width           =   2580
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
      Left            =   3150
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   375
      Width           =   3405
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
      Left            =   6600
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   375
      Width           =   5145
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Ubicacion (Region - Provincia - Distrito)"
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
      Left            =   75
      TabIndex        =   3
      Tag             =   "No"
      Top             =   75
      Width           =   4380
   End
End
Attribute VB_Name = "FrmSimbolo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Double, IDLISTA As Double, IDORGANIZACION As Double
Private FECHA As String, TIPO As String, NOMBRE As String
Private APELLIDOP As String, APELLIDOM As String, NUMERO As Integer
Private LE As String, SEXO As String * 1
Private VERIFICA As String * 1, Estado As Byte, OBSERVACION As String
Private IDREGION As Double, IDPROVINCIA As Double










Private Sub CmdJurado_Click()
  'TJurado.Pin = False
      'FrmBuscaJurado.Show vbModal
  
       ' If TJurado.Pin = True Then
       '    LblIDJurado.Caption = TJurado.IDJURADO
       '    LblJurado.Caption = TJurado.JURADO
           
        '   Call Actualizar(" AND Organizacion.idjurado = '" & Val(Trim(LblIDJurado.Caption)) & "'  ")
         '  If RsA.RecordCount <> 0 Then
         '     DataGrid1.Caption = "" & RsA.RecordCount & " Listas"
         '  End If
        'End If
    

  
End Sub

Private Sub CmdSalir_Click()
  Unload Me
End Sub





Private Sub CmdUbicacion_Click()
  Dim Criterio As String

  
  TConsulta.Pin = False
  
  'FrmUbicacion.Show vbModal
  
  If TConsulta.Pin = True Then
  
  
  'LblIDRegion.Caption = ""
  'LblIDProvincia.Caption = ""
  LblIDDistrito.Caption = ""
 '' LblRegion.Caption = ""
  'LblProvincia.Caption = ""
  'LblDistrito.Caption = ""
     
  '   If 'TUbicacion.IDDISTRITO <> 0 Then
        
      ' Criterio = " AND Organizacion .tipo = 'Local' AND Organizacion.loca = 'Distrital' AND Organizacion.idregion = '?' AND Organizacion.idprovincia = '?' AND Organizacion.iddistrito = '?' "
      '  Criterio = SQLParams(Criterio, TUbicacion.IDREGION, TUbicacion.IDPROVINCIA, TUbicacion.IDDISTRITO)
        
       ' LblIDRegion.Caption = TUbicacion.IDREGION
       ' LblIDProvincia.Caption = TUbicacion.IDPROVINCIA
       ' LblIDDistrito.Caption = TUbicacion.IDDISTRITO
       ' LblRegion.Caption = TUbicacion.REGION
       ' LblProvincia.Caption = TUbicacion.PROVINCIA
       ' LblDistrito.Caption = TUbicacion.DISTRITO
      ' ElseIf TUbicacion.IDPROVINCIA <> 0 Then
        Criterio = " AND Organizacion .tipo = 'Local' AND Organizacion.loca = 'Provincial' AND Organizacion.idregion = '?' AND Organizacion.idprovincia = '?' "
        'Criterio = SQLParams(Criterio, TUbicacion.IDREGION, TUbicacion.IDPROVINCIA)

       ' LblIDRegion.Caption = TUbicacion.IDREGION
       ' LblIDProvincia.Caption = TUbicacion.IDPROVINCIA
       ' LblRegion.Caption = TUbicacion.REGION
       ' LblProvincia.Caption = TUbicacion.PROVINCIA
      '
      ' ElseIf TUbicacion.IDREGION <> 0 Then
       
        Criterio = " AND Organizacion .tipo = 'Regional' AND Organizacion.idregion = '?' "
      '  Criterio = SQLParams(Criterio, TUbicacion.IDREGION)
       
       
       ' LblIDRegion.Caption = TUbicacion.IDREGION
       ' LblRegion.Caption = TUbicacion.REGION
              
      ' Else
       
      '  Exit Sub
        
      'End If
    
  End If
  
  Call Actualizar(Criterio)
  DataGrid1.Caption = "" & RsA.RecordCount & " Listas"
  
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    On Error Resume Next
      If RsA.State = adStateOpen Then RsA.Close
      RsA.CursorType = adOpenStatic
      RsA.LockType = adLockReadOnly
      Grabar = 1
    On Error GoTo 0
End Sub
Private Sub Form_Resize()
  Call PosicionarControles
  
End Sub










Private Sub Actualizar(Optional sCriterio As String = "")
    On Error Resume Next
      If RsA.State = adStateOpen Then RsA.Close
      
      RsA.CursorType = adOpenDynamic
      RsA.LockType = adLockOptimistic


 If RsA.State = adStateOpen Then RsA.Close
 sSql = "SELECT Organizacion.codigo AS codigo," & _
 "Organizacion.simbolo AS Sbo, " & _
 "Organizacion.tipo + ' ' +  Organizacion.loca AS Tipo, " & _
 "Organizacion.denominacion AS Denominacion, " & _
 "Region.nombre as Region, Provincia.nombre as Provincia, " & _
 "Distrito.nombre as Distrito " & _
 "FROM (((Organizacion LEFT JOIN Region ON Organizacion.idregion = Region.codigo) " & _
 "LEFT JOIN Provincia ON Organizacion.idprovincia = Provincia.codigo) " & _
 "LEFT JOIN Distrito ON Organizacion.iddistrito = Distrito.codigo) " & _
 "LEFT JOIN Jurados ON Organizacion.idjurado = Jurados.codigo WHERE organizacion.codigo <> 0 ? " & _
 "ORDER BY Organizacion.tipo, Organizacion.loca, Organizacion.denominacion"
 RsA.Source = SQLParams(sSql, sCriterio)
 RsA.Open
 Set DataGrid1.DataSource = RsA


      DataGrid1.Columns(0).Width = 0
      DataGrid1.Columns(1).Width = 500
      DataGrid1.Columns(2).Width = 1550
      DataGrid1.Columns(2).Locked = True
      DataGrid1.Columns(3).Width = 8000
      DataGrid1.Columns(3).Locked = True
      DataGrid1.Columns(4).Width = 1400
      DataGrid1.Columns(4).Locked = True
      DataGrid1.Columns(5).Width = 1600
      DataGrid1.Columns(5).Locked = True
      DataGrid1.Columns(6).Width = 1700
      DataGrid1.Columns(6).Locked = True


On Error GoTo 0

 
End Sub



Private Sub PosicionarControles()
 DataGrid1.Top = Me.Top + 1700
 DataGrid1.Left = Me.Left
 DataGrid1.Width = Me.Width
 DataGrid1.Height = Me.Height - 2000
 'FraBuscar.Move FraBotones.Left, FraBotones.Top
End Sub

Private Sub OptO_Click(Index As Integer)
  If OptO(0).Value = True Then Campo = "region"
  If OptO(1).Value = True Then Campo = "provincia"
  If OptO(2).Value = True Then Campo = "distrito"
  
  RsA.Sort = Campo

  For I = 0 To OptO.Count - 1
      OptO(I).Value = False
  Next I
  
End Sub
