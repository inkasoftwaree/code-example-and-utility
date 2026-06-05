VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmEstad 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Estadística de Ingresos"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   9975
   Icon            =   "FrmEstad.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   9975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   4755
      Left            =   0
      TabIndex        =   0
      Top             =   1200
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   8387
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   512
      ForeColor       =   12582912
      MouseIcon       =   "FrmEstad.frx":0442
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Estadísticas por Fechas"
      TabPicture(0)   =   "FrmEstad.frx":045E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "SSPanel1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Estadísticas por Grupo"
      TabPicture(1)   =   "FrmEstad.frx":047A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "SSPanel2"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.PictureBox SSPanel2 
         BackColor       =   &H00C0C0C0&
         Height          =   3735
         Left            =   -74640
         ScaleHeight     =   3675
         ScaleWidth      =   9315
         TabIndex        =   1
         Top             =   555
         Width           =   9375
         Begin VB.CommandButton CmdGrup 
            Caption         =   "&Visualizar"
            Height          =   855
            Left            =   8160
            Picture         =   "FrmEstad.frx":0496
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Guarda la data en archivo Excel"
            Top             =   120
            Width           =   975
         End
         Begin VB.Frame Frame4 
            Height          =   735
            Left            =   120
            TabIndex        =   13
            Top             =   120
            Width           =   6135
            Begin MSDataListLib.DataCombo DbGru 
               Bindings        =   "FrmEstad.frx":08D8
               DataField       =   "NUM_RES"
               DataSource      =   "Ado_LisGru"
               Height          =   315
               Left            =   960
               TabIndex        =   15
               Top             =   240
               Width           =   5055
               _ExtentX        =   8916
               _ExtentY        =   556
               _Version        =   393216
               ListField       =   "NUM_RES"
               Text            =   ""
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Grupo :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   240
               TabIndex        =   14
               Top             =   240
               Width           =   600
            End
         End
         Begin VB.Frame Frame2 
            Height          =   975
            Left            =   6360
            TabIndex        =   9
            Top             =   0
            Width           =   1575
            Begin VB.TextBox TxtPersonas 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "#,##0;(#,##0)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   240
               Locked          =   -1  'True
               TabIndex        =   10
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Nº de Personas"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   120
               TabIndex        =   11
               Top             =   240
               Width           =   1260
            End
         End
         Begin MSDataGridLib.DataGrid DatGrupo 
            Bindings        =   "FrmEstad.frx":090B
            Height          =   2175
            Left            =   120
            TabIndex        =   12
            Top             =   1200
            Width           =   9015
            _ExtentX        =   15901
            _ExtentY        =   3836
            _Version        =   393216
            AllowUpdate     =   0   'False
            BorderStyle     =   0
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "Nª L.E"
               Caption         =   "Nª L.E"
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
               DataField       =   "Apellidos y Nombres"
               Caption         =   "Apellidos y Nombres"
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
            BeginProperty Column02 
               DataField       =   "Fecha"
               Caption         =   "Fecha"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   1349.858
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   4905.071
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1140.095
               EndProperty
            EndProperty
         End
         Begin MSAdodcLib.Adodc Ado_Res 
            Height          =   330
            Left            =   120
            Top             =   1320
            Visible         =   0   'False
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   3
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   "DSN=dispensa"
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   "dispensa"
            OtherAttributes =   ""
            UserName        =   "Dispensa"
            Password        =   "JMVA"
            RecordSource    =   "Select 'Nª L.E'=NUMDLE,'Apellidos y Nombres'=APE_NOM, 'Fecha'=FECGRA FROM Dispensa_ Where NUM_RES='' order by APE_NOM"
            Caption         =   "Ado_Res"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
         Begin MSAdodcLib.Adodc AdoPerso 
            Height          =   330
            Left            =   360
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   3
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   "DSN=dispensa"
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   "dispensa"
            OtherAttributes =   ""
            UserName        =   "Dispensa"
            Password        =   "JMVA"
            RecordSource    =   "Select count(NUMDLE) FROM Dispensa_ "
            Caption         =   "Adodc1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
         Begin MSAdodcLib.Adodc Ado_LisGru 
            Height          =   375
            Left            =   240
            Top             =   600
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   661
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   1
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   3
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   "DSN=dispensa"
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   "dispensa"
            OtherAttributes =   ""
            UserName        =   "Dispensa"
            Password        =   "JMVA"
            RecordSource    =   "Select DISTINCT NUM_RES from Dispensa_ ORDER BY NUM_RES"
            Caption         =   "Adodc1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
      End
      Begin VB.PictureBox SSPanel1 
         BackColor       =   &H00C0C0C0&
         Height          =   3975
         Left            =   120
         ScaleHeight     =   3915
         ScaleWidth      =   9555
         TabIndex        =   2
         Top             =   435
         Width           =   9615
         Begin VB.CommandButton CmdVer 
            Caption         =   "&Visualizar"
            Height          =   975
            Left            =   8520
            Picture         =   "FrmEstad.frx":0921
            Style           =   1  'Graphical
            TabIndex        =   19
            ToolTipText     =   "Guarda la data en archivo Excel"
            Top             =   120
            Width           =   975
         End
         Begin VB.Frame Frame3 
            Height          =   1095
            Left            =   180
            TabIndex        =   7
            Top             =   90
            Width           =   3615
            Begin VB.ComboBox CmbOpc 
               Height          =   315
               ItemData        =   "FrmEstad.frx":0D63
               Left            =   1680
               List            =   "FrmEstad.frx":0D76
               Style           =   2  'Dropdown List
               TabIndex        =   17
               Top             =   240
               Width           =   975
            End
            Begin MSComCtl2.DTPicker DatFecha1 
               Height          =   375
               Left            =   1680
               TabIndex        =   16
               Top             =   600
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   661
               _Version        =   393216
               CustomFormat    =   "dd/mm/yyyy"
               Format          =   23658497
               CurrentDate     =   36591
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Desde la fecha :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   240
               TabIndex        =   8
               Top             =   360
               Width           =   1290
            End
         End
         Begin VB.Frame Frame1 
            Height          =   1095
            Left            =   4080
            TabIndex        =   3
            Top             =   120
            Width           =   4095
            Begin VB.TextBox txtnumdisp 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "#,##0;(#,##0)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2520
               Locked          =   -1  'True
               TabIndex        =   22
               Top             =   600
               Width           =   1335
            End
            Begin VB.TextBox TxtGrupos 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "#,##0;(#,##0)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2160
               Locked          =   -1  'True
               TabIndex        =   4
               Top             =   240
               Width           =   1455
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Cantidad de Dispensados:"
               DragMode        =   1  'Automatic
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   240
               TabIndex        =   21
               Top             =   600
               Width           =   2145
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Cantidad de Grupos :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   240
               TabIndex        =   5
               Top             =   240
               Width           =   1725
            End
         End
         Begin MSDataGridLib.DataGrid DatDispe 
            Bindings        =   "FrmEstad.frx":0D8B
            Height          =   2415
            Left            =   120
            TabIndex        =   6
            Top             =   1320
            Width           =   9255
            _ExtentX        =   16325
            _ExtentY        =   4260
            _Version        =   393216
            AllowUpdate     =   0   'False
            BorderStyle     =   0
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "Nª L.E"
               Caption         =   "Nª L.E"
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
               DataField       =   "Apellidos Y Nombres"
               Caption         =   "Apellidos Y Nombres"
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
            BeginProperty Column02 
               DataField       =   "Resolucion"
               Caption         =   "Resolucion"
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
            BeginProperty Column03 
               DataField       =   "Fecha"
               Caption         =   "Fecha"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   1035.213
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   4124.977
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1454.74
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1140.095
               EndProperty
            EndProperty
         End
         Begin MSAdodcLib.Adodc Ado_est_Dis 
            Height          =   330
            Left            =   120
            Top             =   600
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   3
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   "DSN=dispensa"
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   "dispensa"
            OtherAttributes =   ""
            UserName        =   "Dispensa"
            Password        =   "JMVA"
            RecordSource    =   $"FrmEstad.frx":0DA5
            Caption         =   "Ado_est_Dis"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
         Begin MSAdodcLib.Adodc Ado_Cant_Resol 
            Height          =   615
            Left            =   0
            Top             =   1080
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   1085
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   3
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   "DSN=dispensa"
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   "dispensa"
            OtherAttributes =   ""
            UserName        =   "Dispensa"
            Password        =   "JMVA"
            RecordSource    =   "Select count(NUM_RES) FROM Dispensa_"
            Caption         =   "Ado_Cant_Resol"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
      End
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00C0E0FF&
      Caption         =   "Sistema de Control de Dispensas"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   720
      TabIndex        =   20
      Top             =   840
      Width           =   3255
   End
   Begin VB.Image Image1 
      Height          =   1065
      Left            =   6120
      Picture         =   "FrmEstad.frx":0E34
      Top             =   0
      Width           =   3855
   End
   Begin VB.Image Image2 
      Height          =   1065
      Left            =   0
      Picture         =   "FrmEstad.frx":E492
      Top             =   0
      Width           =   6150
   End
End
Attribute VB_Name = "FrmEstad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Private Sub CmbLista_Click()
'    If Me.CmbLista.Text = X Then Vz = 0
'    If Me.CmbLista.Text = Y Then Vz = 1
'End Sub

Private Sub CmbLista_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub Cmdver_Click()
  On Error GoTo Contfec
    
    ' Intervalo de grupos por fechas definidas por el usuario
    Me.TxtGrupos = 0
    Me.Ado_est_Dis.RecordSource = "Select 'Nª L.E'=NUMDLE,'Apellidos y Nombres'=APE_NOM,'Resolucion'=NUM_RES, 'Fecha'=FECGRA FROM Dispensa_ Where FECGRA " & Me.CmbOpc & "'" & Format$(Me.DatFecha1, "dd/mm/yyyy") & "' ORDER BY APE_NOM"
    Me.Ado_est_Dis.Refresh
    Me.DatDispe.Refresh
    
    ' Cantidad de Grupos
    Me.Ado_Cant_Resol.RecordSource = "Select Distinct NUM_RES FROM Dispensa_ Where FECGRA " & Me.CmbOpc & "'" & Format$(Me.DatFecha1, "dd/mm/yyyy") & "' Group by NUM_RES"
    Me.Ado_Cant_Resol.Refresh
    Me.Ado_Cant_Resol.Recordset.MoveLast
    Me.TxtGrupos = Me.Ado_Cant_Resol.Recordset.RecordCount
    Me.Ado_Cant_Resol.Recordset.Close

    ' Cantidad de Dispensados por fecha
    PConsulta 1, "Select Count(NUMDLE) from Dispensa_ where FECGRA " & Me.CmbOpc & "'" & Format$(Me.DatFecha1, "dd/mm/yyyy") & "'"
    Me.txtnumdisp.Text = rs1.Fields(0)
    rs1.Close
    
Contfec:
    If Err.Number = 3021 Then
      Exit Sub
    End If
End Sub

Private Sub Cmdver_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub DatDispe_DblClick()

   Show
End Sub

Private Sub DatDispe_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub DatFecha1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub DatFecha2_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub DatGrupo_DblClick()

   Show
End Sub

Private Sub DatGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub DbGru_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub Dtmovexp_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub Form_Load()
 Me.DatFecha1 = Format$(Date, "dd/mm/yyyy")
End Sub

Private Sub CmdGrup_Click()
    ' Busqueda por Grupo
    Me.Ado_Res.Recordset.Close
'    Me.Ado_Res.RecordSource = "Select 'Nª L.E'=NUMDLE,'Apellidos y Nombres'=APE_NOM,'Fecha'=FECGRA FROM Dispensa_ Where NUM_RES='" & Me.DbGru & "' AND MOT_ELE='" & frmprincipal.Datcmbmotivo.Text & "' and TIPDIS='" & frmprincipal.Datele.Text & "' order by APE_NOM"
    Me.Ado_Res.RecordSource = "Select 'Nª L.E'=NUMDLE,'Apellidos y Nombres'=APE_NOM,'Fecha'=FECGRA FROM Dispensa_ Where NUM_RES='" & Me.DbGru & "'"
    Me.Ado_Res.Refresh
    Me.DatGrupo.Refresh
    
    ' Cantidad de Personas
    Me.AdoPerso.RecordSource = "Select count(NUMDLE) FROM Dispensa_ Where NUM_RES='" & Me.DbGru & "'"
    Me.AdoPerso.Refresh
    Me.TxtPersonas = Me.AdoPerso.Recordset.Fields(0)
    Me.AdoPerso.Recordset.Close
End Sub

Private Sub CmdGrup_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub SSTab1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub Text1_GotFocus()
    Text1.SelStart = 0
    Text1.SelLength = Len(Text1.Text)
End Sub

Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
 frmprincipal.TxtLE.SetFocus
 Unload Me
End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
' Me.Text1.SetFocus
' Busca_Movimi
'End If
If Not (Chr(KeyAscii) >= "0" And Chr(KeyAscii) <= "9") And Not (KeyAscii = 8) Then
    KeyAscii = 0
End If
End Sub

'Public Sub Busca_Movimi()
'If frmprincipal.Txtle <> "" Then
'  Me.Adomovimexp.RecordSource = "select 'Nº Expediente'=Cod_exp, 'Nº Documento'=Num_dle, 'Fecha'=Fec_exp, 'Hora'=Hor_fec, 'Solicitante'=Nom_sol, 'Estado'=Sta_exp, Tipo from Cons_Movi_Exp where Num_dle='" & frmprincipal.Txtle & "'"
'  Me.Adomovimexp.Refresh
'  Me.Dtmovexp.Refresh
'  If Me.Adomovimexp.Recordset.RecordCount = 0 Then
'   Me.Adomovimexp.RecordSource = "select 'Nº Expediente'=Cod_exp, 'Nº Documento'=Num_dle, 'Fecha'=Fec_exp, 'Hora'=Hor_fec, 'Solicitante'=Nom_sol, 'Estado'=Sta_exp, Tipo from Cons_Movi_Exp " & _
'                                 " Where Cod_exp = 0"
'   Me.Adomovimexp.Refresh
'   Me.Dtmovexp.Refresh
'  End If
'  Cantidad
'End If
'End Sub

'Public Sub Cantidad()
'  Set cmd = New ADODB.Command
'  Set cmd.ActiveConnection = Conex
'  cmd.CommandText = "Sp_ContaMovexp"
'  cmd.CommandType = adCmdStoredProc
'  cmd.CommandTimeout = 20
'  cmd.Parameters("@di1").Value = Me.Text1
'  Set rs2 = cmd.Execute()
'  If Not rs2.BOF Or Not rs2.EOF Then Me.Text2 = rs2.Fields(0)
'  rs2.Close
'End Sub
