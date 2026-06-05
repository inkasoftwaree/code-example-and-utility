VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmReciente 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cargo"
   ClientHeight    =   5775
   ClientLeft      =   540
   ClientTop       =   435
   ClientWidth     =   11445
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   Icon            =   "FrmEnvios.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   11445
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   3  'Align Left
      Height          =   5775
      Left            =   0
      Negotiate       =   -1  'True
      TabIndex        =   2
      Top             =   0
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   10186
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporte"
            Object.ToolTipText     =   "Cargo"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "envia"
            Object.ToolTipText     =   "Enviar "
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.CheckBox ChkChequeado 
      BackColor       =   &H00800000&
      Caption         =   "&Seleccionar Todos"
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   600
      TabIndex        =   0
      Top             =   0
      Width           =   2415
   End
   Begin MSComctlLib.ListView Lsv 
      Height          =   5220
      Left            =   675
      TabIndex        =   1
      Top             =   225
      Width           =   10635
      _ExtentX        =   18759
      _ExtentY        =   9208
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      HoverSelection  =   -1  'True
      TextBackground  =   -1  'True
      _Version        =   393217
      ForeColor       =   0
      BackColor       =   12648447
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.Label LblTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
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
      Height          =   255
      Left            =   525
      TabIndex        =   3
      Top             =   0
      Width           =   11595
   End
End
Attribute VB_Name = "FrmReciente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Obj, I As Integer

Public Sub Recibe(Optional strCriterio As String = "")
    
    Dim objMovimiento As clsMovimiento, Rs As ADODB.Recordset
    Set objMovimiento = New clsMovimiento
    Set Rs = objMovimiento.MuestraCargos(strCriterio)
    Lsv.ListItems.Clear
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        For I = 1 To Rs.RecordCount
            Set Obj = Lsv.ListItems.Add(I, , "" & Rs!Expediente, "cargo", "cargo")
            
            Obj.SubItems(1) = "" & Rs!Escrito
            
            Lsv.ListItems(I).Tag = "" & Rs!Codigo
            Lsv.ListItems(I).ToolTipText = "Fecha Ingreso: " & Rs!FechaIngreso
                        
            If Not IsNull(Rs!fechaenvio) Then
                Lsv.ListItems(I).ForeColor = vbRed
                Lsv.ListItems(I).Checked = True
            End If
            
            Obj.SubItems(2) = "" & Rs!Materia
            
            Obj.SubItems(3) = "" & Rs!FechaIngreso
            Obj.SubItems(4) = "" & Rs!Area
            Obj.SubItems(5) = "" & Rs!Personal
            
            Rs.MoveNext
        Next I
    End If
    
    Set objMovimiento = Nothing
    Set Rs = Nothing
    
End Sub

Private Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    Select Case Button.Key
        
    Case "reporte"
        Dim objReporte As clsReporte
        Set objReporte = New clsReporte
        objReporte.Cargo
        Set objReporte = Nothing
        
    Case "envia":
        Dim objMovimiento As clsMovimiento
        Set objMovimiento = New clsMovimiento
        For I = 1 To Lsv.ListItems.Count
            If Lsv.ListItems(I).Checked = True Then
                objMovimiento.EnviaDocumento TDefecto.CodigoSubArea, 0, _
                TDefecto.CodigoEstado, "RECIEN INGRESADO", 0 & Lsv.ListItems(I).Tag
            ElseIf Lsv.ListItems(I).Checked = False Then
                objMovimiento.AnulaEnviaDocumento 0 & Lsv.ListItems(I).Tag
            End If
        Next I
        
        Set objMovimiento = Nothing
                For I = 1 To Lsv.ListItems.Count
            If Lsv.ListItems(I).Checked = True Then
                objMovimiento.EnviaDocumento TDefecto.CodigoSubArea, 0, _
                TDefecto.CodigoEstado, "RECIEN INGRESADO", 0 & Lsv.ListItems(I).Tag
            ElseIf Lsv.ListItems(I).Checked = False Then
                objMovimiento.AnulaEnviaDocumento 0 & Lsv.ListItems(I).Tag
            End If
        Next I
        Call Recibe
        
    Case "sale":
        Unload Me
        Set FrmReciente = Nothing
        
    End Select
    
End Sub

Private Sub ChkChequeado_Click()
    
    If ChkChequeado.Value = 1 Then
        For I = 1 To Lsv.ListItems.Count
            Lsv.ListItems(I).Checked = True
        Next I
    ElseIf ChkChequeado.Value = 0 Then
        For I = 1 To Lsv.ListItems.Count
            Lsv.ListItems(I).Checked = False
        Next I
    End If
    
End Sub

Private Sub Form_Load()
    
    Dim objFunciones As ClsFunciones
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    Set objFunciones = Nothing
    
    Dim Col
    
    Lsv.ColumnHeaders.Clear
    Lsv.CheckBoxes = True
    
    Lsv.ColumnHeaderIcons = FrmDibujos.Image16
    
    Lsv.SmallIcons = FrmDibujos.Image16
    
    Lsv.Icons = FrmDibujos.Image16
    
    Set Col = Lsv.ColumnHeaders.Add(, , "Expediente", 1850, lvwColumnLeft) '2
    Set Col = Lsv.ColumnHeaders.Add(, , "Escrito", 1000, lvwColumnLeft) '3
    Set Col = Lsv.ColumnHeaders.Add(, , "Materia", 1850, lvwColumnLeft) '45
    Set Col = Lsv.ColumnHeaders.Add(, , "Fecha ingreso", 2500, lvwColumnLeft) '6
    Set Col = Lsv.ColumnHeaders.Add(, , "Area a enviar", 2600, lvwColumnLeft) '6
    Set Col = Lsv.ColumnHeaders.Add(, , "Responsable A enviar", 2000, lvwColumnLeft) '6
    
    Lsv.View = lvwReport
    Lsv.Gridlines = True
    
    Barrita.ImageList = FrmDibujos.Image48
    Barrita.Buttons("reporte").Image = "reporte"
    Barrita.Buttons("envia").Image = "vete"
    Barrita.Buttons("envia").ToolTipText = "Enviar a " & TDefecto.NombreSubArea
    Barrita.Buttons("sale").Image = "sale"
    
    Call Recibe
    
End Sub


Private Sub Form_Resize()
    Call PosicionarControles
End Sub

Private Sub lsv_DblClick()
    
    If Lsv.ListItems.Count = 0 Then Exit Sub
    FrmDocumento.MoverCursor 0 & Val(Lsv.ListItems(Lsv.SelectedItem.Index).Tag)
    Unload Me
    Set FrmReciente = Nothing
    FrmDocumento.Show vbModal
    
    
End Sub

Private Sub PosicionarControles()
    
    LblTitulo.Move Barrita.Width, 0, Me.Width - Barrita.Width
    ChkChequeado.Move Barrita.Width, 0
    
    Lsv.Move Barrita.Width, LblTitulo.Top + LblTitulo.Height, Me.Width - Barrita.Width, Me.Height - (LblTitulo.Height + 100)
    
    
End Sub
