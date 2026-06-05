VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmEliminado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro Eliminados"
   ClientHeight    =   8325
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12420
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "FrmEliminados.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8325
   ScaleWidth      =   12420
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker TxtFEcha1 
      Height          =   360
      Left            =   9540
      TabIndex        =   0
      Tag             =   "Daton"
      Top             =   60
      Width           =   1380
      _ExtentX        =   2434
      _ExtentY        =   635
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777215
      CalendarForeColor=   0
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "dd/MM/yy"
      Format          =   58589187
      CurrentDate     =   37180
      MinDate         =   -108750
   End
   Begin MSComCtl2.DTPicker TxtFEcha2 
      Height          =   360
      Left            =   10965
      TabIndex        =   1
      Tag             =   "Daton"
      Top             =   45
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   635
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777215
      CalendarForeColor=   0
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "dd/MM/yy"
      Format          =   58589187
      CurrentDate     =   37180
      MinDate         =   -108750
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   75
      TabIndex        =   2
      Top             =   75
      Width           =   4350
      _ExtentX        =   7673
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "busca"
            Object.ToolTipText     =   "Buscar"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "valida"
            Object.ToolTipText     =   "Validar registro"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   7215
      Left            =   0
      TabIndex        =   3
      Top             =   1050
      Width           =   12390
      _ExtentX        =   21855
      _ExtentY        =   12726
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   53
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
            LCID            =   10250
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
            LCID            =   10250
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   2
      BeginProperty Split0 
         ScrollBars      =   1
         Size            =   216
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
      BeginProperty Split1 
         RecordSelectors =   0   'False
         Size            =   257
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FrmEliminado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ObjFunciones As ClsFunciones, Rs As ADODB.Recordset

Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "busca":
        Call MuestraExpedientesEliminados(MuestraCriterio)
    Case "sale":
        Unload Me
        Set FrmEliminado = Nothing
    Case "valida"
        If Rs.State = adStateClosed Then Exit Sub
        If Rs.RecordCount = 0 Then Exit Sub
        
        If MsgBox("El Legajo " & Rs!legajo & " se va a Validar " & Chr(13) & _
        "SI para Validar, NO para cancelar", vbYesNo) = vbYes Then
        Call RestaurarExpediente
    End If
    
End Select
End Sub

Private Sub Form_Initialize()
    DataGrid1.Splits(0).Size = 88
    DataGrid1.Splits(0).AllowSizing = False
    DataGrid1.Splits(0).SizeMode = dbgExact
End Sub

Private Sub Form_Load()
    Set ObjFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    
    TxtFEcha1.Value = Date
    TxtFEcha2.Value = Date
    
    Call MuestraExpedientesEliminados(" AND (Elimina.fechaingreso BETWEEN '" & Date & "' AND '" & Date + 1 & "')  ")
    
    Barra.ImageList = FrmDibujos.Image48
    Barra.Buttons("busca").Image = "busquita"
    Barra.Buttons("valida").Image = "valida"
    Barra.Buttons("sale").Image = "sale"
    
    ObjFunciones.QuitarMenuFormulario (Me.hwnd)
    
End Sub


Function MuestraCriterio() As String
    
    Dim varCriterio As String
    
    varCriterio = " AND (Elimina.fechaingreso BETWEEN '" & TxtFEcha1.Value & "' AND '" & TxtFEcha2.Value + 1 & "')  "
    
    If Trim(varCriterio) = "" Then
        MsgBox ("Por favor ingrese algun criterio")
        Exit Function
    End If
    
    MuestraCriterio = varCriterio
    
End Function
Private Sub MuestraExpedientesEliminados(strCriterio As String)
    Dim ObjExpediente As New ClsExpediente
    Set Rs = ObjExpediente.MuestraExpedientesEliminados(strCriterio)
    Set ObjExpediente = Nothing
    
    Set DataGrid1.DataSource = Rs
    
    With DataGrid1.Splits(0)
        
        .Columns(0).Width = 0
        
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        
        .Columns(3).Caption = "Tipo"
        .Columns(3).Width = 1650
        .Columns(3).WrapText = True
        .Columns(3).Button = True
        .Columns(3).NumberFormat = "1"
        
        .Columns(4).Caption = "Legajo"
        .Columns(4).Width = 1200
        .Columns(4).WrapText = True
        
        .Columns(5).Width = 0
        .Columns(6).Width = 0
        .Columns(7).Width = 0
        .Columns(8).Width = 0
        .Columns(9).Width = 0
        .Columns(10).Width = 0
        .Columns(11).Width = 0
        .Columns(12).Width = 0
        .Columns(13).Width = 0
        .Columns(14).Width = 0
        .Columns(15).Width = 0
        .Columns(16).Width = 0
        .Columns(17).Width = 0
        .Columns(18).Width = 0
        .Columns(19).Width = 0
        .Columns(20).Width = 0
        .Columns(21).Width = 0
        .Columns(22).Width = 0
        .Columns(23).Width = 0
        .Columns(24).Width = 0
        .Columns(25).Width = 0
        .Columns(26).Width = 0
        .Columns(27).Width = 0
        .Columns(28).Width = 0
        .Columns(29).Width = 0
        .Columns(30).Width = 0
        .Columns(31).Width = 0

    End With
    
    With DataGrid1.Splits(1)
        .Columns(0).Width = 0
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        .Columns(3).Width = 0
        .Columns(4).Width = 0
        
        
        .Columns(5).Caption = "Expediente"
        .Columns(5).Width = 1200
        .Columns(5).Button = True
        
        .Columns(6).Caption = "Naturaleza"
        .Columns(6).Width = 1500
        .Columns(6).WrapText = True
        
        
        .Columns(7).Caption = "Proceso"
        .Columns(7).Width = 1500
        .Columns(7).WrapText = True
        
        .Columns(8).Caption = "Materia"
        .Columns(8).Width = 2000
        .Columns(8).WrapText = True
        .Columns(8).Button = True
        
        .Columns(9).Caption = "Demandante"
        .Columns(9).Width = 2000
        .Columns(9).WrapText = True
        .Columns(9).Button = True
        
        .Columns(10).Caption = "Demandado"
        .Columns(10).Width = 2000
        .Columns(10).WrapText = True
        .Columns(10).Button = True
        
        .Columns(11).Caption = "Parte Civil"
        .Columns(11).Width = 3000
        .Columns(11).WrapText = True
        .Columns(11).Button = True
        
        .Columns(12).Caption = "Juzgado"
        .Columns(12).Width = 2000
        .Columns(12).WrapText = True
        .Columns(12).Button = True
        
        .Columns(13).Caption = "Fiscalia"
        .Columns(13).Width = 2000
        .Columns(13).WrapText = True
        .Columns(13).Button = True
        
        .Columns(14).Caption = "Sala"
        .Columns(14).Width = 2000
        .Columns(14).WrapText = True
        .Columns(14).Button = True
        
        .Columns(15).Caption = "Región"
        .Columns(15).Width = 1500
        .Columns(16).Caption = "Provincia"
        .Columns(16).Width = 2000
        .Columns(17).Caption = "Distrito"
        .Columns(17).Width = 2200
        
        .Columns(18).Caption = "Detalle"
        .Columns(18).Width = 6000
        .Columns(18).WrapText = True
        .Columns(18).Button = True
        
        .Columns(19).Caption = "Estado"
        .Columns(19).Width = 1500
        .Columns(19).WrapText = True
        .Columns(19).Button = True
        
        .Columns(20).Caption = "Monto"
        .Columns(20).Width = 1000
        
        .Columns(21).Width = 0
        .Columns(22).Width = 0
        .Columns(23).Width = 0
        .Columns(24).Width = 0
        .Columns(25).Width = 0
        .Columns(26).Width = 0
        .Columns(27).Width = 0
        .Columns(28).Width = 0
        .Columns(29).Width = 0
        .Columns(30).Width = 0
        .Columns(31).Width = 0
     
        
    End With
End Sub

Private Sub RestaurarExpediente()
'    Dim ObjExpediente As New ClsExpediente, varResultado As String
'    varResultado = ObjExpediente.RestauraExpedienteEliminado(0 & Rs!Codigo, Rs!legajo, Rs!año, Rs!IDTipo)
'    If varResultado = "" Then
'        Call MuestraExpedientesEliminados(MuestraCriterio)
'    Else
'        MsgBox (varResultado)
'    End If
'    Set ObjExpediente = Nothing
End Sub




