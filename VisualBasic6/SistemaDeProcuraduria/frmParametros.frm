VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmParametros 
   Caption         =   "Parametros"
   ClientHeight    =   7455
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8355
   Icon            =   "frmParametros.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7455
   ScaleWidth      =   8355
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdGrabar 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   6570
      Picture         =   "frmParametros.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Grabar"
      Top             =   6435
      Width           =   800
   End
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   7470
      Picture         =   "frmParametros.frx":2594
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir"
      Top             =   6420
      Width           =   800
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6315
      Left            =   45
      TabIndex        =   1
      Top             =   45
      Width           =   8265
      _ExtentX        =   14579
      _ExtentY        =   11139
      _Version        =   393216
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Variables"
      TabPicture(0)   =   "frmParametros.frx":425E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label13"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label11"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label10"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label12"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label14"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label15"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label16"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "TxtWeb"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "TxtEmail"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "TxtFax"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "TxtTelefono2"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "txtTitulo"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "TxtTelefono1"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "txtDireccion"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "OptVerificaClave(1)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "OptVerificaClave(0)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).ControlCount=   16
      TabCaption(1)   =   "Sistema"
      TabPicture(1)   =   "frmParametros.frx":427A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtHost"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "txtCorreo1"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "txtNombre1"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "txtCorreo2"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "txtNombre2"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Label1"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "Label2"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "Label3"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "Label4"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "Label5"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "Label6"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "Label7"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).ControlCount=   12
      TabCaption(2)   =   "Lista de Usuarios"
      TabPicture(2)   =   "frmParametros.frx":4296
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "DataGrid1"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin VB.OptionButton OptVerificaClave 
         BackColor       =   &H8000000B&
         Caption         =   "Ingresar sin Clave"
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
         Height          =   285
         Index           =   0
         Left            =   135
         TabIndex        =   31
         Top             =   4185
         Value           =   -1  'True
         Width           =   2325
      End
      Begin VB.OptionButton OptVerificaClave 
         BackColor       =   &H8000000B&
         Caption         =   "Ingresar con Clave"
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
         Height          =   285
         Index           =   1
         Left            =   150
         TabIndex        =   30
         Top             =   4485
         Width           =   2475
      End
      Begin VB.TextBox txtDireccion 
         BackColor       =   &H00FFFFFF&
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
         Height          =   615
         Left            =   135
         MaxLength       =   200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   28
         Tag             =   "Dato"
         Top             =   1665
         Width           =   7995
      End
      Begin VB.TextBox TxtTelefono1 
         BackColor       =   &H00FFFFFF&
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
         Height          =   390
         Left            =   135
         MaxLength       =   12
         TabIndex        =   12
         Tag             =   "Dato"
         Top             =   2655
         Width           =   1365
      End
      Begin VB.TextBox txtTitulo 
         BackColor       =   &H00FFFFFF&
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
         Height          =   615
         Left            =   135
         MaxLength       =   200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   11
         Tag             =   "Dato"
         Top             =   720
         Width           =   7995
      End
      Begin VB.TextBox TxtTelefono2 
         BackColor       =   &H00FFFFFF&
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
         Height          =   390
         Left            =   1575
         MaxLength       =   12
         TabIndex        =   10
         Tag             =   "Dato"
         Top             =   2655
         Width           =   1455
      End
      Begin VB.TextBox TxtFax 
         BackColor       =   &H00FFFFFF&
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
         Height          =   390
         Left            =   3105
         MaxLength       =   12
         TabIndex        =   9
         Tag             =   "Dato"
         Top             =   2655
         Width           =   1515
      End
      Begin VB.TextBox TxtEmail 
         BackColor       =   &H00FFFFFF&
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
         Height          =   390
         Left            =   135
         MaxLength       =   30
         TabIndex        =   8
         Tag             =   "Dato"
         Top             =   3510
         Width           =   3075
      End
      Begin VB.TextBox TxtWeb 
         BackColor       =   &H00FFFFFF&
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
         Height          =   390
         Left            =   3330
         MaxLength       =   100
         TabIndex        =   7
         Tag             =   "Dato"
         Top             =   3510
         Width           =   3705
      End
      Begin VB.TextBox txtHost 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -74235
         TabIndex        =   6
         Top             =   450
         Width           =   2055
      End
      Begin VB.TextBox txtCorreo1 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -74850
         TabIndex        =   5
         Top             =   1650
         Width           =   1755
      End
      Begin VB.TextBox txtNombre1 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -72990
         TabIndex        =   4
         Top             =   1650
         Width           =   3495
      End
      Begin VB.TextBox txtCorreo2 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -74850
         TabIndex        =   3
         Top             =   2730
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.TextBox txtNombre2 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -72930
         TabIndex        =   2
         Top             =   2730
         Visible         =   0   'False
         Width           =   3435
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "frmParametros.frx":42B2
         Height          =   5835
         Left            =   -74955
         TabIndex        =   13
         Top             =   405
         Width           =   8115
         _ExtentX        =   14314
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
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Web"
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
         Left            =   3330
         TabIndex        =   27
         Tag             =   "No"
         Top             =   3195
         Width           =   435
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Titulo del Reporte"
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
         Left            =   135
         TabIndex        =   26
         Tag             =   "No"
         Top             =   450
         Width           =   1755
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Direccion"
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
         Left            =   135
         TabIndex        =   25
         Tag             =   "No"
         Top             =   1395
         Width           =   900
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 1"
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
         Left            =   135
         TabIndex        =   24
         Tag             =   "No"
         Top             =   2385
         Width           =   1050
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 2"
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
         Left            =   1575
         TabIndex        =   23
         Tag             =   "No"
         Top             =   2385
         Width           =   1050
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fax"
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
         Left            =   3105
         TabIndex        =   22
         Tag             =   "No"
         Top             =   2385
         Width           =   345
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "E-m@il"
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
         Left            =   135
         TabIndex        =   21
         Tag             =   "No"
         Top             =   3195
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "SMTP"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -74910
         TabIndex        =   20
         Top             =   510
         Width           =   555
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Correo para ...."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -74850
         TabIndex        =   19
         Top             =   1050
         Width           =   1530
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Correo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -74850
         TabIndex        =   18
         Top             =   1350
         Width           =   645
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nombre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -72990
         TabIndex        =   17
         Top             =   1350
         Width           =   735
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Correo con copia ..."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -74850
         TabIndex        =   16
         Top             =   2130
         Visible         =   0   'False
         Width           =   1980
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Nombre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -72870
         TabIndex        =   15
         Top             =   2370
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Correo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -74850
         TabIndex        =   14
         Top             =   2430
         Visible         =   0   'False
         Width           =   645
      End
   End
End
Attribute VB_Name = "frmParametros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private strSQL As String
Private ObjFunciones As ClsFunciones
Private Rs As ADODB.Recordset

Private Sub CmdGrabar_Click()
    
    Dim objConexion As ClsConexion, intResultado As Integer
    Set objConexion = New ClsConexion
    
    intResultado = objConexion.Actualizacion("DELETE FROM Ratio")
    
    strSQL = "Insert Into Ratio (titulo'?', direccion'?', telefono1'?', telefono2'?', fax'?', " & _
    "email'?', web'?', smtp'?', correo1'?', nombre1'?', correo2'?', nombre2'?', clave'?') "
    
    intResultado = objConexion.Actualizacion( _
    ObjFunciones.Prm(strSQL, txtTitulo.Text, txtDireccion.Text, _
    TxtTelefono1.Text, TxtTelefono2.Text, TxtFax.Text, TxtEmail.Text, _
    TxtWeb.Text, txtHost.Text, txtCorreo1.Text, _
    txtNombre1.Text, txtCorreo2.Text, txtNombre2.Text, _
    IIf(OptVerificaClave(1).Value = True, "1", "0")))
    
    Set objConexion = Nothing
    
    Dim ObjSeguridad As clsSeguridad
    Set ObjSeguridad = New clsSeguridad
    ObjSeguridad.RefrescaRatios TUsuario.Codigo
    Set ObjSeguridad = Nothing
    
    Unload Me
    
End Sub

Private Sub CmdSalir_Click()
    Unload Me
    Set frmParametros = Nothing
End Sub

Private Sub DataGrid1_ButtonClick(ByVal ColIndex As Integer)
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    Dim frmPrivilegios As frmPrivilegios
    Set frmPrivilegios = New frmPrivilegios
    frmPrivilegios.PermisosDe Rs!IDPersonal
    frmPrivilegios.Show vbModal
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    Set ObjFunciones = New ClsFunciones
    ObjFunciones.QuitarMenuFormulario (Me.hwnd)
    Actualizar
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set ObjFunciones = Nothing
End Sub

Public Sub Actualizar()
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta("SELECT * FROM Ratio")
    If Rs.RecordCount <> 0 Then
        txtTitulo.Text = "" & Rs!Titulo
        txtHost.Text = "" & Rs!smtp
        TxtEmail.Text = "" & Rs!Email
        TxtWeb.Text = "" & Rs!Web
        TxtTelefono1.Text = "" & Rs!TELEFONO1
        TxtTelefono2.Text = "" & Rs!TELEFONO2
        TxtFax.Text = "" & Rs!FAX
        txtDireccion.Text = "" & Rs!Direccion
        txtCorreo1.Text = "" & Rs!Correo1
        txtNombre1.Text = "" & Rs!Nombre1
        txtCorreo2.Text = "" & Rs!Correo2
        txtNombre2.Text = "" & Rs!Nombre2
    End If
    Set objConexion = Nothing
    Set Rs = Nothing
    
    Dim ObjSeguridad  As clsSeguridad
    Set ObjSeguridad = New clsSeguridad
    Set Rs = ObjSeguridad.ReporteUsuarios
    Set DataGrid1.DataSource = Rs
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Caption = "Usuarios"
    DataGrid1.Columns(1).Width = 6000
    DataGrid1.Columns(1).Button = True
    
    DataGrid1.Caption = Rs.RecordCount & " Registros"
    
    Set ObjSeguridad = Nothing
    
End Sub

