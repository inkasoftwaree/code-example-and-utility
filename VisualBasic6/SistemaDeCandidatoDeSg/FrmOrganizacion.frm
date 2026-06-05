VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmOrganizacion 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Registro Organizaciones Politicas"
   ClientHeight    =   9405
   ClientLeft      =   -2.45715e5
   ClientTop       =   11790
   ClientWidth     =   9390
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   -1  'True
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   HasDC           =   0   'False
   Icon            =   "FrmOrganizacion.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9405
   ScaleWidth      =   9390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   6525
      TabIndex        =   59
      Tag             =   "Dato"
      Top             =   270
      Width           =   780
   End
   Begin VB.Frame FraDato 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3660
      Left            =   60
      TabIndex        =   42
      Top             =   60
      Width           =   9300
      Begin MSComCtl2.DTPicker TxtFecha 
         Height          =   360
         Left            =   1260
         TabIndex        =   1
         Tag             =   "Dato"
         Top             =   300
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         CalendarForeColor=   0
         CalendarTrailingForeColor=   16711680
         CustomFormat    =   "yyyy"
         Format          =   59703299
         UpDown          =   -1  'True
         CurrentDate     =   37180
      End
      Begin VB.CommandButton CmdBorrar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7320
         Picture         =   "FrmOrganizacion.frx":144A
         Style           =   1  'Graphical
         TabIndex        =   66
         Tag             =   "Dato"
         ToolTipText     =   "Borrar foto"
         Top             =   1020
         Width           =   330
      End
      Begin VB.CommandButton CmdAbrir 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7680
         Picture         =   "FrmOrganizacion.frx":17D4
         Style           =   1  'Graphical
         TabIndex        =   65
         Tag             =   "Dato"
         ToolTipText     =   "Abrir archivo para la foto"
         Top             =   1020
         Width           =   330
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   2.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4500
         TabIndex        =   46
         Top             =   75
         Width           =   1680
         Begin VB.OptionButton OptTacha 
            BackColor       =   &H00000000&
            Caption         =   "&EXCLUIDO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   225
            Index           =   1
            Left            =   60
            TabIndex        =   47
            Tag             =   "Dato"
            Top             =   300
            Width           =   1200
         End
         Begin VB.OptionButton OptTacha 
            BackColor       =   &H00000000&
            Caption         =   "&NO EXCLUIDO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   0
            Left            =   60
            TabIndex        =   48
            Tag             =   "Dato"
            Top             =   75
            Value           =   -1  'True
            Width           =   1515
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   2.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   2325
         TabIndex        =   43
         Top             =   75
         Width           =   2055
         Begin VB.OptionButton OptInscripcion 
            BackColor       =   &H00000000&
            Caption         =   "INS &PROVISIONAL"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   1
            Left            =   60
            TabIndex        =   45
            Tag             =   "Dato"
            Top             =   300
            Width           =   1950
         End
         Begin VB.OptionButton OptInscripcion 
            BackColor       =   &H00000000&
            Caption         =   "INS. &DEFINITIVA"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   0
            Left            =   75
            TabIndex        =   44
            Tag             =   "Dato"
            Top             =   60
            Value           =   -1  'True
            Width           =   1770
         End
      End
      Begin VB.CommandButton CmdTipoOrganizacion 
         Appearance      =   0  'Flat
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   2.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   75
         MaskColor       =   &H00000000&
         Picture         =   "FrmOrganizacion.frx":1B5E
         Style           =   1  'Graphical
         TabIndex        =   2
         Tag             =   "Dato"
         ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
         Top             =   975
         Width           =   50
      End
      Begin VB.CommandButton CmdRegion 
         Appearance      =   0  'Flat
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   2.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   75
         MaskColor       =   &H00000000&
         Picture         =   "FrmOrganizacion.frx":1CA8
         Style           =   1  'Graphical
         TabIndex        =   4
         Tag             =   "Dato"
         ToolTipText     =   "Selecionar region"
         Top             =   2130
         Width           =   50
      End
      Begin VB.CommandButton CmdProvincia 
         Appearance      =   0  'Flat
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   2.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2400
         MaskColor       =   &H00000000&
         Picture         =   "FrmOrganizacion.frx":1DF2
         Style           =   1  'Graphical
         TabIndex        =   6
         Tag             =   "Dato"
         ToolTipText     =   "Selecionar provincia"
         Top             =   2130
         Width           =   50
      End
      Begin VB.CommandButton CmdDistrito 
         Appearance      =   0  'Flat
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   2.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5400
         MaskColor       =   &H00000000&
         Picture         =   "FrmOrganizacion.frx":1F3C
         Style           =   1  'Graphical
         TabIndex        =   8
         Tag             =   "Dato"
         ToolTipText     =   "Selecionar distrito"
         Top             =   2100
         Width           =   50
      End
      Begin VB.TextBox TxtLE 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   6540
         MaxLength       =   8
         TabIndex        =   18
         Tag             =   "Dato"
         Top             =   3225
         Width           =   1245
      End
      Begin VB.TextBox TxtApellidoM 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   4560
         MaxLength       =   100
         TabIndex        =   16
         Tag             =   "Dato"
         Top             =   3225
         Width           =   1935
      End
      Begin VB.TextBox TxtApellidoP 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2520
         MaxLength       =   100
         TabIndex        =   14
         Tag             =   "Dato"
         Top             =   3225
         Width           =   2000
      End
      Begin VB.TextBox TxtNombre 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   75
         MaxLength       =   100
         TabIndex        =   12
         Tag             =   "Dato"
         Top             =   3225
         Width           =   2385
      End
      Begin VB.TextBox TxtNumero 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   60
         MaxLength       =   50
         TabIndex        =   0
         Tag             =   "Dato"
         Top             =   300
         Width           =   1185
      End
      Begin VB.TextBox TxtDenominacion 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1530
         MaxLength       =   150
         TabIndex        =   3
         Tag             =   "Dato"
         Top             =   1425
         Width           =   7680
      End
      Begin VB.TextBox TxtDireccion 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1080
         MaxLength       =   250
         TabIndex        =   10
         Tag             =   "Dato"
         Top             =   2580
         Width           =   8115
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LOGO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   7500
         TabIndex        =   67
         Tag             =   "No"
         Top             =   90
         Width           =   480
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "&RESOLUCIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   64
         Top             =   60
         Width           =   1125
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "&REGIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   63
         Top             =   1830
         Width           =   660
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "&DENOMINACIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   62
         Top             =   1560
         Width           =   1365
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "&ORGANIZACIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   61
         Top             =   705
         Width           =   1335
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&JURADO ELECTORAL ESPECIAL"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2580
         TabIndex        =   58
         Tag             =   "Dato"
         Top             =   705
         Width           =   2640
      End
      Begin VB.Label LblIDTipoOrganizacion 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "IDTIPO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1800
         TabIndex        =   57
         Tag             =   "Dato"
         Top             =   705
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.Label LblTipoOrganizacion 
         BackColor       =   &H00000040&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   75
         TabIndex        =   56
         Tag             =   "Dato"
         Top             =   975
         Width           =   2355
      End
      Begin VB.Image ImgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1170
         Left            =   8175
         Stretch         =   -1  'True
         Tag             =   "Dato"
         Top             =   150
         Width           =   1050
      End
      Begin VB.Label LblIDRegion 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "IDRegion"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   975
         TabIndex        =   55
         Tag             =   "Dato"
         Top             =   1830
         Visible         =   0   'False
         Width           =   765
      End
      Begin VB.Label LblIDProvincia 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "IDProvincia"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3900
         TabIndex        =   54
         Tag             =   "Dato"
         Top             =   1830
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.Label LblIDDistrito 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "IDDistrito"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   7050
         TabIndex        =   53
         Tag             =   "Dato"
         Top             =   1830
         Visible         =   0   'False
         Width           =   780
      End
      Begin VB.Label LblRegion 
         BackColor       =   &H00000040&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   75
         TabIndex        =   52
         Tag             =   "Dato"
         Top             =   2130
         Width           =   2280
      End
      Begin VB.Label LblProvincia 
         BackColor       =   &H00000040&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   51
         Tag             =   "Dato"
         Top             =   2130
         Width           =   2955
      End
      Begin VB.Label LblDistrito 
         BackColor       =   &H00000040&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5400
         TabIndex        =   50
         Tag             =   "Dato"
         Top             =   2130
         Width           =   3765
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&PROVINCIA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2400
         TabIndex        =   5
         Tag             =   "No"
         Top             =   1830
         Width           =   960
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&DISTRITO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   5400
         TabIndex        =   7
         Tag             =   "No"
         Top             =   1830
         Width           =   855
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "APELLIDO PATERNO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2550
         TabIndex        =   13
         Tag             =   "No"
         Top             =   2970
         Width           =   1710
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "APELLIDO MATERNO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   4575
         TabIndex        =   15
         Tag             =   "No"
         Top             =   2970
         Width           =   1755
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LE/DNI"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   6525
         TabIndex        =   17
         Tag             =   "No"
         Top             =   2970
         Width           =   570
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NOMBRE PROMOTOR"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   11
         Tag             =   "No"
         Top             =   2970
         Width           =   1815
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "DIRECCIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   9
         Tag             =   "No"
         Top             =   2700
         Width           =   960
      End
      Begin VB.Label LblJurado 
         BackColor       =   &H00000040&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2580
         TabIndex        =   49
         Tag             =   "Dato"
         Top             =   975
         Width           =   4635
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmOrganizacion.frx":2086
      Height          =   2610
      Left            =   60
      TabIndex        =   41
      Top             =   3750
      Width           =   9300
      _ExtentX        =   16404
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
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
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
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   895
      Left            =   75
      TabIndex        =   35
      Top             =   6360
      Width           =   9195
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "Delet"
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
         Left            =   3240
         Picture         =   "FrmOrganizacion.frx":209B
         Style           =   1  'Graphical
         TabIndex        =   72
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar"
         Top             =   120
         Width           =   600
      End
      Begin VB.CommandButton CmdSalir 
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
         Left            =   8550
         Picture         =   "FrmOrganizacion.frx":32FD
         Style           =   1  'Graphical
         TabIndex        =   71
         ToolTipText     =   "Salir"
         Top             =   90
         Width           =   600
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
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
         Left            =   1350
         Picture         =   "FrmOrganizacion.frx":3FC7
         Style           =   1  'Graphical
         TabIndex        =   70
         ToolTipText     =   "Cancelar"
         Top             =   120
         Width           =   600
      End
      Begin VB.CommandButton CmdEditar 
         Appearance      =   0  'Flat
         Caption         =   "E&dita"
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
         Left            =   720
         Picture         =   "FrmOrganizacion.frx":5229
         Style           =   1  'Graphical
         TabIndex        =   69
         ToolTipText     =   "Editar"
         Top             =   120
         Width           =   600
      End
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         Caption         =   "&Grab"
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
         Left            =   60
         Picture         =   "FrmOrganizacion.frx":5EF3
         Style           =   1  'Graphical
         TabIndex        =   68
         ToolTipText     =   "Grabar"
         Top             =   120
         Width           =   600
      End
      Begin VB.CommandButton CmdPersonero 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Perso"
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
         Left            =   3870
         Picture         =   "FrmOrganizacion.frx":64B5
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Personero"
         Top             =   120
         Width           =   600
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   0
         Left            =   5625
         Picture         =   "FrmOrganizacion.frx":717F
         Style           =   1  'Graphical
         TabIndex        =   39
         TabStop         =   0   'False
         ToolTipText     =   "Primer Registros"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   1
         Left            =   6150
         Picture         =   "FrmOrganizacion.frx":78D0
         Style           =   1  'Graphical
         TabIndex        =   38
         TabStop         =   0   'False
         ToolTipText     =   "Anterior Registros"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   2
         Left            =   6675
         Picture         =   "FrmOrganizacion.frx":8048
         Style           =   1  'Graphical
         TabIndex        =   37
         TabStop         =   0   'False
         ToolTipText     =   "Siguiente Registro"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   3
         Left            =   7200
         Picture         =   "FrmOrganizacion.frx":87B8
         Style           =   1  'Graphical
         TabIndex        =   36
         TabStop         =   0   'False
         ToolTipText     =   "Ultimo Registro Registro"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdOrdenar 
         Appearance      =   0  'Flat
         Caption         =   "&Orde"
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
         Left            =   1980
         Picture         =   "FrmOrganizacion.frx":8F02
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Ordenar"
         Top             =   120
         Width           =   600
      End
      Begin VB.CommandButton CmdBuscar 
         Appearance      =   0  'Flat
         Caption         =   "&Busc"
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
         Left            =   2610
         Picture         =   "FrmOrganizacion.frx":A164
         Style           =   1  'Graphical
         TabIndex        =   20
         Tag             =   "Dato"
         ToolTipText     =   "Buscar"
         Top             =   120
         Width           =   600
      End
   End
   Begin VB.Frame FraOrdenar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   75
      TabIndex        =   30
      Top             =   8100
      Visible         =   0   'False
      Width           =   9195
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "C&ODIGO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   0
         Left            =   75
         TabIndex        =   33
         Top             =   75
         Width           =   1185
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&TIPO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   32
         Top             =   300
         Width           =   1110
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&DENOMINACIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   31
         Top             =   525
         Width           =   2310
      End
   End
   Begin VB.Frame FraBuscar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   75
      TabIndex        =   22
      Top             =   7350
      Visible         =   0   'False
      Width           =   9195
      Begin VB.CommandButton CmdCancelar 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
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
         Left            =   8550
         Picture         =   "FrmOrganizacion.frx":AE2E
         Style           =   1  'Graphical
         TabIndex        =   40
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&TIPO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   34
         Top             =   300
         Width           =   825
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "C&ODIGO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   75
         TabIndex        =   29
         Top             =   75
         Width           =   1245
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   2925
         TabIndex        =   28
         Top             =   375
         Width           =   4290
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "D&ENOMINACIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   27
         Top             =   600
         Value           =   -1  'True
         Width           =   2100
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&DISTRITO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   5
         Left            =   2625
         TabIndex        =   26
         Top             =   75
         Width           =   1275
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&PROVINICIA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   4
         Left            =   1350
         TabIndex        =   25
         Top             =   375
         Width           =   1500
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&REGIÓN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   1350
         TabIndex        =   24
         Top             =   75
         Width           =   1125
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&JEE"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   6
         Left            =   4125
         TabIndex        =   23
         Top             =   75
         Width           =   825
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   885
      Left            =   8550
      TabIndex        =   60
      Top             =   8100
      Width           =   9195
   End
   Begin VB.Menu MnuEdicion 
      Caption         =   "Edicion"
      Visible         =   0   'False
      Begin VB.Menu MnuBorrarSecion 
         Caption         =   "Borrar Seccion"
      End
      Begin VB.Menu MnuEditar 
         Caption         =   "Editar Seccion"
      End
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "Mensaje"
      End
   End
End
Attribute VB_Name = "FrmOrganizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Integer, IDTIPO As Integer
Private DENOMINACION As String, NUMERO As String, FECHA As String * 4
Private DIRECCION As String, INSCRIPCION As Byte, Estado As Byte
Private UBIGEO As String * 6
Private NOMBRE As String, APELLIDOP As String, APELLIDOM As String, LE As String
Private CRITERIOBUSCAR As String

Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEditar.Enabled = Estado: CmdEliminar.Enabled = Estado
  CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If Grabar = 2 Then
     CmdBuscar.Enabled = False
   Else
     CmdBuscar.Enabled = True
  End If
  
End Sub
Private Sub CmdAbrir_Click()
  FrmPrincipal.Cajacomun.ShowOpen
  ImgFoto.Picture = LoadPicture(FrmPrincipal.Cajacomun.FileName)

End Sub

Private Sub CmdBorrar_Click()
Set ImgFoto.Picture = Nothing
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
     
     If Val(Trim(LblIDTipoOrganizacion.Caption)) = 4 Then
        Call PBuscaJurado
     End If
     
  End If
  
End Sub



Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs1.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs1.MoveFirst
            Case 1: Rs1.Move -1
                    If Rs1.BOF = True Then Rs1.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 2: Rs1.Move 1
                    If Rs1.EOF = True Then Rs1.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 3: If Rs1.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs1.MoveLast
     End Select
  On Error GoTo 0
End Sub
Private Sub CmdOrdenar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = False
  FraOrdenar.Visible = True

End Sub

Private Sub CmdBuscar_Click()
  FraBuscar.Visible = True
  FraBotones.Visible = False
  FraOrdenar.Visible = False
  TxtBuscar.SetFocus
End Sub
Private Sub CmdCancelar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = True
End Sub

Private Sub CmdEditar_Click()
  Grabar = 2
  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call MoverCursor
  If Rs1.State = adStateOpen Then
     If Rs1.State = adStateOpen And Rs1.RecordCount <> 0 Then Marca = Rs1.Bookmark
  End If
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEditar.Enabled = False
  
  Call PContieneLista
  
End Sub

Private Sub CmdEliminar_Click()
 If Rs1.State = adStateClosed Then Exit Sub
 If Rs1.RecordCount = 0 Then Exit Sub

  If MsgBox("Seguro que desea eliminar la Organizacion Politica y sus Personeros", vbQuestion + 4) = 6 Then
     CODIGO = 0 & Rs1!CODIGO
     sSql = "SELECT Lista.idorganizacion FROM Lista WHERE Lista.idorganizacion = ?"
     RsC.Source = SQLParams(sSql, CODIGO)
     RsC.Open
     If RsC.RecordCount > 0 Then
        Resp = MsgBox("No se puede eliminar la Organizacion Politica porque contiene Lista de Candidatos", vbExclamation)
        RsC.Close: Exit Sub
     End If
     RsC.Close
  
     sSql = "DELETE FROM Organizacion WHERE CODIGO = ?"
     Cmd.CommandText = SQLParams(sSql, CODIGO)
     Cmd.Execute
     

     
     Call Actualizar(CRITERIOBUSCAR)
        
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)
         
     If Rs1.RecordCount <= 0 Then
        Call PObj(Me, True, True)
        Call BotonesMantenimiento(False)
     End If
  End If
End Sub

Private Sub CmdGrabar_Click()
  If Trim(TxtDenominacion.Text) = "" Then
     MsgBox ("Por favor ingrese la Denominacion")
     Exit Sub
  End If
  
  If Trim(LblTipoOrganizacion.Caption) = "REGIONAL" And Val(Trim(LblIDRegion.Caption)) <= 0 Then
     MsgBox ("Por favor ingrese la Region")
     Exit Sub
    ElseIf Trim(LblTipoOrganizacion.Caption) = "LOCAL PROVINCIAL" And Val(Trim(LblIDProvincia.Caption)) <= 0 Then
     MsgBox ("Por favor ingrese la Provincia")
     Exit Sub
    ElseIf Trim(LblTipoOrganizacion.Caption) = "LOCAL DISTRITAL" And Val(Trim(LblIDDistrito.Caption)) <= 0 Then
      MsgBox ("Por favor ingrese la Distrito")
      Exit Sub
    ElseIf Trim(LblTipoOrganizacion.Caption) = "" Then
        MsgBox ("Por favor ingrese Tipo de Organizacion Politica")
        Exit Sub
  End If
     
  Call Variables
  
  If PRepetido = True Then Exit Sub
  
  If Grabar = 1 Then
     sSql = "INSERT INTO Organizacion (idproceso, fecha, numero, idtipo, denominacion, " & _
     "direccion, ubigeo, inscripcion, nombre, apellidop, apellidom, le, estado, ingreso, " & _
     "fechaingreso) VALUES " & _
     "('?','?','?','?','?','?','?','?','?','?','?','?','?','?', GETDATE())"
     Cmd.CommandText = SQLParams(sSql, Glo.idproceso, FECHA, NUMERO, IDTIPO, DENOMINACION, DIRECCION, UBIGEO, _
     INSCRIPCION, NOMBRE, APELLIDOP, APELLIDOM, LE, Estado, Glo.IDUSUARIO)
     Cmd.Execute

     If RsC.State = adStateOpen Then RsC.Close
     sSql = "SELECT SCOPE_IDENTITY() AS CODIGO"
     RsC.Source = sSql
     RsC.Open
     If RsC.RecordCount <> 0 Then
       TxtCodigo.Text = "" & RsC!CODIGO
       CODIGO = 0 & RsC!CODIGO
     End If
     RsC.Close

    ElseIf Grabar = 2 Then
     sSql = "UPDATE Organizacion SET idtipo = '?', fecha = '?', numero = '?', " & _
     " denominacion = '?', direccion = '?', ubigeo = '?', inscripcion = '?', nombre = '?', " & _
     "apellidop= '?', apellidom = '?', le = '?', estado = '?', edicion = '?', fechaedicion = GETDATE() " & _
     "WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, IDTIPO, FECHA, NUMERO, DENOMINACION, DIRECCION, _
                       UBIGEO, INSCRIPCION, NOMBRE, APELLIDOP, APELLIDOM, LE, Estado, Glo.IDUSUARIO, CODIGO)
     Cmd.Execute
  End If
  'Ingresar Dibujo
  Call PInsertarDatos

   
 'Fin de ingresar Dibujo
 
 
  If Grabar = 1 Then Call Actualizar(" WHERE Organizacion.codigo = " & Val(Trim(TxtCodigo.Text)))
  If Grabar = 2 Then
     Call Actualizar(CRITERIOBUSCAR)
     Rs1.Find " codigo = '" & Val(Trim(CODIGO)) & "'"
  End If
  
  Grabar = 1
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)
  Call PObj(Me, True, True)
  DataGrid1.Enabled = True
  OptInscripcion(0).Value = True
  OptTacha(0).Value = True
  TxtNumero.SetFocus
End Sub







Private Sub CmdPersonero_Click()
 If Rs1.State = adStateClosed Then Exit Sub
 If Rs1.RecordCount = 0 Then Exit Sub
  TConsulta.NOMBRE = "Personero"
  TConsulta.ID = 0 & Rs1!CODIGO
  FrmPersonero.Show vbModal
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
     
     If Val(Trim(LblIDTipoOrganizacion.Caption)) = 3 Then
        Call PBuscaJurado
     End If
     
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
     
     If Val(Trim(LblIDTipoOrganizacion.Caption)) = 2 Then
        Call PBuscaJurado
     End If
  End If
  
  



End Sub

Private Sub CmdRevertir_Click()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call PObj(Me, True, True)
    TxtNombre.SetFocus
    DataGrid1.Enabled = True
    OptInscripcion(0).Value = True
    OptTacha(0).Value = True
    If Rs1.State = adStateOpen Then
       If Rs1.RecordCount = 0 Then
          Call BotonesMantenimiento(False)
       End If
    End If
End Sub
Private Sub CmdSalir_Click()
    Unload Me
End Sub


Private Sub PosicionarControles()
  FraDato.Move 50, 50, Me.Width - 200
  DataGrid1.Move 50, FraDato.Height + 100, FraDato.Width, (Me.Height - FraDato.Height) - 1550
  
  FraBotones.Move 50, Me.Height - 1400, FraDato.Width

  FraOrdenar.Move 50, FraBotones.Top, FraDato.Width
  FraBuscar.Move 50, FraBotones.Top, FraDato.Width
  CmdSalir.Move FraBotones.Width - CmdSalir.Width - 50
  
End Sub

Private Sub Actualizar(Optional sCriterio As String = "")

 If Rs1.State = adStateOpen Then Rs1.Close
 sSql = "SELECT TOP 50 Organizacion.codigo AS codigo," & _
 "Organizacion.fecha AS fecha, Organizacion.numero AS numero, " & _
 "Organizacion.idtipo AS idtipo, TipoOrganizacion.nombre AS TIPO, " & _
 "Organizacion.denominacion AS DENOMINACION, " & _
 "Jurados.nombre as JURADO, Ubigeo.ubiregion AS idregion, Ubigeo.region AS region, " & _
 "Ubigeo.ubiprovincia AS idprovincia, Ubigeo.provincia AS provincia, " & _
 "Ubigeo.ubidistrito AS iddistrito, Ubigeo.distrito as distrito, " & _
 "Organizacion.direccion AS direccion, Organizacion.inscripcion AS inscripcion, " & _
 "Organizacion.nombre AS nombre, Organizacion.apellidop AS apellidop, " & _
 "Organizacion.apellidom AS apellidom, Organizacion.le AS le, Organizacion.estado AS estado " & _
 "FROM Organizacion LEFT JOIN Ubigeo ON Organizacion.ubigeo = Ubigeo.ubigeo " & _
 "LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo " & _
 "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
 "WHERE Organizacion.estado <> 2 ? " & _
 "ORDER BY TipoOrganizacion.nombre, Organizacion.denominacion"
 Rs1.Source = SQLParams(sSql, sCriterio)
 Rs1.Open
 Set DataGrid1.DataSource = Rs1
 Call sGrid
 
End Sub

Private Sub CmdTipoOrganizacion_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "TipoOrganizacion"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblJurado.Caption = ""
     LblIDTipoOrganizacion.Caption = TConsulta.ID
     LblTipoOrganizacion.Caption = TConsulta.NOMBRE
  End If
End Sub

Private Sub sGrid()

 DataGrid1.Columns(0).Width = 0
 DataGrid1.Columns(1).Width = 0
 DataGrid1.Columns(2).Width = 0
 DataGrid1.Columns(3).Width = 0
 DataGrid1.Columns(4).Width = 2000
 DataGrid1.Columns(5).Width = 4700
 DataGrid1.Columns(6).Width = 1900
 
 DataGrid1.Columns(7).Width = 0
 DataGrid1.Columns(8).Width = 0
 DataGrid1.Columns(9).Width = 0
 DataGrid1.Columns(10).Width = 0
 DataGrid1.Columns(11).Width = 0
 DataGrid1.Columns(12).Width = 0
 DataGrid1.Columns(13).Width = 0
 DataGrid1.Columns(14).Width = 0
 DataGrid1.Columns(15).Width = 0
 DataGrid1.Columns(16).Width = 0
 DataGrid1.Columns(17).Width = 0
 DataGrid1.Columns(18).Width = 0
 DataGrid1.Columns(19).Width = 0
 
End Sub



Private Sub Form_Initialize()
  DataGrid1.Splits(0).Size = 650
  DataGrid1.Splits(0).AllowSizing = False
  DataGrid1.Splits(0).SizeMode = dbgExact

End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()

  Grabar = 1
  
    FrmPrincipal.Cajacomun.Filter = "*.gif|*.gif" 'Commondialog
      
    CmdEditar.Enabled = False
    CmdEliminar.Enabled = False
    CmdOrdenar.Enabled = False
    
  Call PObj(Me, True, True)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  
  TxtCodigo.Locked = True

  TxtFecha.Value = "20/08/02"

  OptInscripcion(0).Value = True
  OptTacha(0).Value = True
  
  Me.Height = 8000
  Me.Width = 9525


End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub

Private Sub MoverCursor()

  If Rs1.State = adStateClosed Then Exit Sub
  If Rs1.EOF = True Or Rs1.BOF = True Then Exit Sub

  TxtCodigo.Text = "" & Rs1!CODIGO
  LblIDTipoOrganizacion.Caption = "" & Rs1!IDTIPO
  LblTipoOrganizacion.Caption = "" & Rs1!TIPO
  
  If Not IsNull(Rs1!FECHA) Then
     TxtFecha.Value = "01/01/" & Rs1!FECHA
  End If
  
  TxtNumero.Text = "" & Rs1!NUMERO
  TxtDenominacion.Text = "" & Rs1!DENOMINACION
  LblIDRegion.Caption = "" & Rs1!IDREGION
  LblIDProvincia.Caption = "" & Rs1!IDPROVINCIA
  LblIDDistrito.Caption = "" & Rs1!IDDISTRITO
  
  LblRegion.Caption = "" & Rs1!REGION
  LblProvincia.Caption = "" & Rs1!PROVINCIA
  LblDistrito.Caption = "" & Rs1!DISTRITO

  LblJurado.Caption = "" & Rs1!JURADO
  
  TxtDireccion.Text = "" & Rs1!DIRECCION
   
  If Not IsNull(Rs1!INSCRIPCION) Then
     If Val(Rs1!INSCRIPCION) = 1 Then OptInscripcion(0).Value = True
     If Val(Rs1!INSCRIPCION) = 0 Then OptInscripcion(1).Value = True
  End If

  TxtNombre.Text = "" & Rs1!NOMBRE
  TxtApellidoP.Text = "" & Rs1!APELLIDOP
  TxtApellidoM.Text = "" & Rs1!APELLIDOM
  TxtLE.Text = "" & Rs1!LE
  
  If Not IsNull(Rs1!Estado) Then
     If Rs1!Estado = 1 Then OptTacha(0).Value = True
     If Rs1!Estado = 0 Then OptTacha(0).Value = False
  End If
  
  'La Imagen
  
  Call PRecogerDatos(0 & Rs1!CODIGO)
End Sub
Private Sub Variables()

  CODIGO = Val(Trim(TxtCodigo.Text))
  IDTIPO = Val(Trim(LblIDTipoOrganizacion.Caption))
    
  If Trim(LblTipoOrganizacion.Caption) = "REGIONAL" Then
     UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & "0000"
    ElseIf Trim(LblTipoOrganizacion.Caption) = "LOCAL PROVINCIAL" Then
     UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
     String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & "00"
    ElseIf Trim(LblTipoOrganizacion.Caption) = "LOCAL DISTRITAL" Then
     UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
     String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
     String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)
  End If
    
  DENOMINACION = UCase(PCaracter(Trim(TxtDenominacion.Text)))
  
  DIRECCION = PCaracter(Trim(TxtDireccion.Text))
  
  If Trim(DIRECCION) = "" Then DIRECCION = "Falta Direccion"
   
  FECHA = Format(TxtFecha.Value, "yyyy")
  NUMERO = Val(Trim(TxtNumero.Text))
  
  NOMBRE = PCaracter(Trim(TxtNombre.Text))
  APELLIDOP = PCaracter(Trim(TxtApellidoP.Text))
  APELLIDOM = PCaracter(Trim(TxtApellidoM.Text))
  LE = PCaracter(Trim(TxtLE.Text))
  
  If OptTacha(0).Value = True Then
     Estado = 1
    ElseIf OptTacha(1).Value = True Then
     Estado = 0
  End If
  
  If OptInscripcion(0).Value = 1 Then
     INSCRIPCION = 1
    ElseIf OptInscripcion(1).Value = 0 Then
     INSCRIPCION = 0
  End If
  

  
End Sub



Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If Grabar = 2 Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGrabar_Click
       ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
     End If
  End If
  Call Cerrar
End Sub

Private Sub Form_Resize()
    Call PosicionarControles
      If TxtNumero.Visible = True Then TxtNumero.SetFocus
End Sub



Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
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

Private Sub LblTipoOrganizacion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdTipoOrganizacion_Click
     ElseIf Button = 2 Then
       LblIDTipoOrganizacion.Caption = 0
       LblTipoOrganizacion.Caption = ""
       LblJurado.Caption = ""
    End If
End Sub

Private Sub OptB_Click(Index As Integer)
    TxtBuscar.SetFocus
End Sub




Private Sub OptO_Click(Index As Integer)
  If OptO(0).Value = True Then Campo = "CODIGO"
  If OptO(1).Value = True Then Campo = "tipo"
  If OptO(2).Value = True Then Campo = "denominacion"
  
  Rs1.Sort = Campo
 
  Call MoverCursor
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)


  FraBotones.Visible = True
  FraOrdenar.Visible = False
  For i = 0 To OptO.Count - 1
      OptO(i).Value = False
  Next i
End Sub




Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)

  If KeyCode = 13 Then
     Rs1.Filter = adFilterNone
     If Trim(TxtBuscar.Text) = "" Then Exit Sub
        
     If OptB(0).Value = True Then Criterio = " AND Organizacion.codigo = " & Val(Trim(TxtBuscar.Text))
     If OptB(1).Value = True Then Criterio = " AND TipoOrganizacion.nombre LIKE  '" & TxtBuscar.Text & "%' "
     If OptB(2).Value = True Then Criterio = " AND Organizacion.denominacion LIKE '%" & TxtBuscar.Text & "%' "
     If OptB(3).Value = True Then Criterio = " AND Region.nombre LIKE  '" & TxtBuscar.Text & "%'  "
     If OptB(4).Value = True Then Criterio = " AND Provincia.nombre LIKE '" & TxtBuscar.Text & "%' "
     If OptB(5).Value = True Then Criterio = " AND Distrito.nombre LIKE  '" & TxtBuscar.Text & "%' "
     If OptB(6).Value = True Then Criterio = " AND Jurados.nombre LIKE  '" & TxtBuscar.Text & "%' "

     CRITERIOBUSCAR = Criterio
     
     Call Actualizar(Criterio)
                      
     FraBuscar.Visible = False
     FraBotones.Visible = True

     Call BotonesMantenimiento(True)
              
     If Rs1.RecordCount = 0 Then
        MnuMensaje.Caption = "No se encontraron coincidencias"
        PopupMenu Mensaje, , Me.Width, 0
        Call BotonesMantenimiento(False)
     End If
     TxtBuscar.Text = ""
     
  End If
  
End Sub



Private Sub TxtDenominacion_Change()
    If Left(Trim(TxtDenominacion.Text), 1) = "#" Then
       TxtDenominacion.Text = "Movimiento Independiente "
       TxtDenominacion.SelStart = Len(TxtDenominacion.Text)
    End If
End Sub

 Function PRepetido() As Boolean
 
  PRepetido = False
  If RsC.State = adStateOpen Then RsC.Close
  sSql = "SELECT Organizacion.codigo AS codigo, " & _
  "Organizacion.denominacion AS denominacion " & _
  "FROM Organizacion WHERE UPPER(LTRIM(RTRIM(Organizacion.denominacion))) LIKE '%?%' "
  RsC.Source = SQLParams(sSql, UCase(DENOMINACION))
  RsC.Open
  If RsC.RecordCount <> 0 Then
     Dim sCodigo As Double
     sCodigo = 0 & RsC!CODIGO
     If Grabar = 1 Then
        Resp = MsgBox("Ya existe una Organizacion Politica con la Denominacion '" & _
        RsC!DENOMINACION & "'" & Chr(13) & "¿desea grabarlo de todas maneras?", vbYesNo + vbCritical)
        If Resp = vbNo Then PRepetido = True
       ElseIf Grabar = 2 Then
        If RsC.RecordCount > 1 Then
           If Val(Trim(TxtCodigo.Text)) <> sCodigo Then
              Resp = MsgBox("Ya existe una Organizacion Politica con la Denominacion '" & _
              RsC!DENOMINACION & "'" & Chr(13) & "¿desea grabarlo de todas maneras?", vbYesNo + vbCritical)
              If Resp = vbNo Then PRepetido = True
           End If
        End If
     End If
  End If
  RsC.Close
     
End Function



Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
 KeyAscii = FNum(KeyAscii, 0, 4000)
End Sub
Private Sub PContieneLista()
  If Rs1.State = adStateOpen Then
     CODIGO = 0 & Rs1!CODIGO
     sSql = "SELECT idorganizacion FROM Lista WHERE idorganizacion = '?'"
     RsC.Source = SQLParams(sSql, CODIGO)
     RsC.Open
     If RsC.RecordCount <> 0 Then
        CmdTipoOrganizacion.Enabled = False
        CmdRegion.Enabled = False
        CmdProvincia.Enabled = False
        CmdDistrito.Enabled = False
        MnuMensaje.Caption = "Contiene Lista"
        PopupMenu Mensaje, , Me.Width, 0
     End If
     RsC.Close
     
  End If
End Sub
Private Sub PInsertarDatos()
  Dim loR As New Recordset
  Dim lnNumero
  Dim fl As Long, i As Long
  Dim Fragment As Long
  Dim Chunks
  Dim varChunk() As Byte
  If ImgFoto.Picture = 0 Then
     sSql = "UPDATE Organizacion SET foto = NULL WHERE codigo = '" & CODIGO & "' "
     Cmd.CommandText = sSql
     Cmd.Execute
     GoTo 10
  End If

  sSql = " SELECT codigo, foto FROM Organizacion WHERE Codigo = '" & CODIGO & "'"
  loR.Open sSql, Cn1, adOpenKeyset, adLockOptimistic

  If loR.EOF Then
     MsgBox ("No existe el registro")
     GoTo 10
  End If
     
  SavePicture ImgFoto.Picture, "pictemp"
  lnNumero = FreeFile
  Open "pictemp" For Binary Access Read As lnNumero

'El fichero hay que partirlo en trozos....
      fl = LOF(lnNumero)    ' Longitud de los datos en el archivo
      If fl = 0 Then Close lnNumero: Exit Sub
      Chunks = fl \ 16384
      Fragment = fl Mod 16384
'limpiamos el campo por si acaso...
      loR!FOTO.AppendChunk Null
      ReDim varChunk(Fragment)
'Tomo un trozo del tamaño necesario
      Get lnNumero, , varChunk()
      loR!FOTO.AppendChunk varChunk()
      ReDim varChunk(16384)
'y ahora los trozos que quedan todos igualitos ...
      For i = 1 To Chunks
        Get lnNumero, , varChunk()
        loR!FOTO.AppendChunk varChunk()
      Next i
      Close lnNumero
'Cerramos el fichero, actualizamos y listo.....
      loR.Update
      loR.Close
10:
End Sub
Private Sub PRecogerDatos(sCodigo As Double)
  Dim loR As New Recordset
  Dim lnNumero, lnFichero
  Dim fl As Long, i As Long
  Dim Fragment As Long
  Dim Chunks
  Dim varChunk() As Byte
  
      'Abrimos la información en el registro que nos interesa....
      sSql = " SELECT foto FROM Organizacion WHERE Codigo = '" & sCodigo & "'"
      Set loR.ActiveConnection = Cn1
      loR.Open sSql, , adOpenKeyset, adLockOptimistic  ', adCmdTable
      
      If Not loR.EOF Then ' Si no existiese el registro no hay nada que devolver....
         lnFichero = FreeFile
         fl = loR!FOTO.ActualSize
         If fl = 0 Then Exit Sub
         Open "pictemp" For Binary Access Write As lnFichero
         Chunks = fl \ 16384
         Fragment = fl Mod 16384
         ReDim varChunk(Fragment)
         varChunk() = loR!FOTO.GetChunk(Fragment)
         Put lnFichero, , varChunk()
         For i = 1 To Chunks
             ReDim varChunk(16384)
             varChunk() = loR!FOTO.GetChunk(16384)
             Put lnFichero, , varChunk()
         Next i
             
         ImgFoto.Picture = LoadPicture("pictemp")
    
         Close lnFichero
            
         On Local Error Resume Next
         If Len(Dir$("pictemp")) Then
            Kill "pictemp"
         End If
         Err = 0
             
      End If
  
      loR.Close
End Sub

Private Sub PBuscaJurado()


  UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
  String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
  String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)
  
  sSql = "Select Jurados.codigo as codigo, Jurados.nombre as jurado FROM Ubigeo " & _
  "LEFT JOIN Jurados ON Ubigeo.idjurado = Jurados.codigo WHERE " & _
  "Ubigeo.ubigeo = '?' "
  PConsulta 0, SQLParams(sSql, UBIGEO)
  If RsC.RecordCount <> 0 Then
     LblJurado.Caption = "" & RsC!JURADO
  End If
  
End Sub
