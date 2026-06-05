VERSION 5.00
Begin VB.Form FrmConsultaOrganizacion 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Consulta Organizaciones Politicas"
   ClientHeight    =   5865
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   10575
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   6.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmConsultaOrganizacion.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   10575
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdExcel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Reporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   6750
      Picture         =   "FrmConsultaOrganizacion.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Imprimir Estadistica"
      Top             =   4500
      Width           =   800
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
      Left            =   9825
      Picture         =   "FrmConsultaOrganizacion.frx":2594
      Style           =   1  'Graphical
      TabIndex        =   46
      ToolTipText     =   "Salir del Formulario"
      Top             =   4650
      Width           =   600
   End
   Begin VB.CommandButton CmdReporte 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Reporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   7875
      Picture         =   "FrmConsultaOrganizacion.frx":325E
      Style           =   1  'Graphical
      TabIndex        =   45
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   4500
      Width           =   800
   End
   Begin VB.CommandButton CmdTipoOrganizacion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7635
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaOrganizacion.frx":4F28
      Style           =   1  'Graphical
      TabIndex        =   43
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   375
      Width           =   50
   End
   Begin VB.CommandButton CmdJurado 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7050
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaOrganizacion.frx":5072
      Style           =   1  'Graphical
      TabIndex        =   41
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   1050
      Width           =   50
   End
   Begin VB.CommandButton CmdOrganizacion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   60
      Picture         =   "FrmConsultaOrganizacion.frx":51BC
      Style           =   1  'Graphical
      TabIndex        =   37
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
      Top             =   360
      Width           =   50
   End
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4350
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaOrganizacion.frx":5306
      Style           =   1  'Graphical
      TabIndex        =   27
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   1050
      Width           =   50
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2025
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaOrganizacion.frx":5450
      Style           =   1  'Graphical
      TabIndex        =   26
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   1050
      Width           =   50
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   75
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaOrganizacion.frx":559A
      Style           =   1  'Graphical
      TabIndex        =   25
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   1050
      Width           =   50
   End
   Begin VB.OptionButton OptFormato 
      BackColor       =   &H00000000&
      Caption         =   "Solo Participaron"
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
      Index           =   3
      Left            =   60
      TabIndex        =   24
      Top             =   2535
      Width           =   2130
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1620
      Left            =   6825
      TabIndex        =   18
      Top             =   1425
      Width           =   3660
      Begin VB.OptionButton OptTachado 
         BackColor       =   &H00000000&
         Caption         =   "To&dos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   2
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   1125
         Width           =   3500
      End
      Begin VB.OptionButton OptTachado 
         BackColor       =   &H00000000&
         Caption         =   "Tachad&os"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   1
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   675
         Width           =   3500
      End
      Begin VB.OptionButton OptTachado 
         BackColor       =   &H00000000&
         Caption         =   "Sin Tac&ha"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   0
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   225
         Value           =   -1  'True
         Width           =   3500
      End
   End
   Begin VB.ComboBox CboEstadistica 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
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
      ItemData        =   "FrmConsultaOrganizacion.frx":56E4
      Left            =   2880
      List            =   "FrmConsultaOrganizacion.frx":56E6
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   1500
      Width           =   2400
   End
   Begin VB.OptionButton OptFormato 
      BackColor       =   &H00000000&
      Caption         =   "Con Denominacion Igua&l"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H008080FF&
      Height          =   315
      Index           =   2
      Left            =   60
      TabIndex        =   15
      Top             =   2160
      Width           =   2895
   End
   Begin VB.OptionButton OptFormato 
      BackColor       =   &H00000000&
      Caption         =   "Estadi&sticas por"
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
      Index           =   0
      Left            =   60
      TabIndex        =   14
      Top             =   1530
      Value           =   -1  'True
      Width           =   2025
   End
   Begin VB.OptionButton OptFormato 
      BackColor       =   &H00000000&
      Caption         =   "Formato por Ubic&acion"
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
      Index           =   1
      Left            =   60
      TabIndex        =   13
      Top             =   1845
      Width           =   2610
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1245
      Left            =   6825
      TabIndex        =   10
      Top             =   3000
      Width           =   3660
      Begin VB.OptionButton OptResumen 
         BackColor       =   &H00000000&
         Caption         =   "&Sin Resumen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   450
         Index           =   0
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   225
         Value           =   -1  'True
         Width           =   3500
      End
      Begin VB.OptionButton OptResumen 
         BackColor       =   &H00000000&
         Caption         =   "&Con Resumen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   450
         Index           =   1
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   750
         Width           =   3500
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1170
      Left            =   60
      TabIndex        =   7
      Top             =   2775
      Width           =   3195
      Begin VB.OptionButton OptPersonero 
         BackColor       =   &H00000000&
         Caption         =   "Con Pe&rsoneros"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   1
         Left            =   100
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   675
         Width           =   3000
      End
      Begin VB.OptionButton OptPersonero 
         BackColor       =   &H00000000&
         Caption         =   "Sin P&ersoneros"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   0
         Left            =   100
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   225
         Value           =   -1  'True
         Width           =   3000
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1620
      Left            =   3300
      TabIndex        =   4
      Top             =   2325
      Width           =   3000
      Begin VB.OptionButton OptProvicional 
         BackColor       =   &H00000000&
         Caption         =   "Org. &Provicionales"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   2
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1125
         Width           =   2900
      End
      Begin VB.OptionButton OptProvicional 
         BackColor       =   &H00000000&
         Caption         =   "Definitivas Provicionales"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   0
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   225
         Value           =   -1  'True
         Width           =   2900
      End
      Begin VB.OptionButton OptProvicional 
         BackColor       =   &H00000000&
         Caption         =   "Org. Definiti&vas"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   400
         Index           =   1
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   675
         Width           =   2900
      End
   End
   Begin VB.TextBox TxtDetalle 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   4500
      Width           =   6240
   End
   Begin VB.Label LblTipoOrganizacion 
      BackColor       =   &H00000040&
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
      Height          =   330
      Left            =   7650
      TabIndex        =   44
      Tag             =   "Dato"
      Top             =   375
      Width           =   2850
   End
   Begin VB.Label LblJurado 
      BackColor       =   &H00000040&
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
      Height          =   330
      Left            =   7050
      TabIndex        =   42
      Tag             =   "Dato"
      Top             =   1050
      Width           =   3435
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDOrganizacion"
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
      Left            =   3600
      TabIndex        =   40
      Top             =   60
      Visible         =   0   'False
      Width           =   1470
   End
   Begin VB.Label LblOrganizacion 
      BackColor       =   &H00000040&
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
      Height          =   330
      Left            =   75
      TabIndex        =   39
      ToolTipText     =   "Hacer un Click para Borrar la Organizacion Politica"
      Top             =   360
      Width           =   7500
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Organi&zacion Politica"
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
      Left            =   60
      TabIndex        =   38
      Tag             =   "No"
      Top             =   75
      Width           =   2040
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Distrito"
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
      Left            =   4350
      TabIndex        =   36
      Tag             =   "No"
      Top             =   750
      Width           =   705
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Provincia"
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
      Left            =   2025
      TabIndex        =   35
      Tag             =   "No"
      Top             =   750
      Width           =   885
   End
   Begin VB.Label LblDistrito 
      BackColor       =   &H00000040&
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
      Height          =   330
      Left            =   4350
      TabIndex        =   34
      Tag             =   "Dato"
      Top             =   1050
      Width           =   2640
   End
   Begin VB.Label LblProvincia 
      BackColor       =   &H00000040&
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
      Height          =   330
      Left            =   2025
      TabIndex        =   33
      Tag             =   "Dato"
      Top             =   1050
      Width           =   2280
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00000040&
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
      Height          =   330
      Left            =   75
      TabIndex        =   32
      Tag             =   "Dato"
      Top             =   1050
      Width           =   1890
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
      Left            =   6090
      TabIndex        =   31
      Tag             =   "Dato"
      Top             =   780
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
      Left            =   3150
      TabIndex        =   30
      Tag             =   "Dato"
      Top             =   780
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
      Left            =   960
      TabIndex        =   29
      Tag             =   "Dato"
      Top             =   780
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Región"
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
      Left            =   60
      TabIndex        =   28
      Top             =   750
      Width           =   645
   End
   Begin VB.Label LblIDTipoOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDTIPORGANIZACION"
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
      Left            =   9450
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   75
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "&Tipo de Organizacion"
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
      Height          =   225
      Left            =   7650
      TabIndex        =   22
      Top             =   75
      Width           =   2325
   End
   Begin VB.Label LblIdJurado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDJurado"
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
      Left            =   8895
      TabIndex        =   16
      Tag             =   "Dato"
      Top             =   765
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Jurado Electoral Especial"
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
      Left            =   7050
      TabIndex        =   0
      Tag             =   "No"
      Top             =   750
      Width           =   2445
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Encabezado"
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
      Left            =   75
      TabIndex        =   1
      Tag             =   "No"
      Top             =   4125
      Width           =   1185
   End
End
Attribute VB_Name = "FrmConsultaOrganizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Buscar As String, DETALLE As String

Private Sub CmdExcel_Click()


    BasConsultaOrganizacion.ConsultaOrganizacion ("")

End Sub

Private Sub CmdReporte_Click()

  Dim Personero As Boolean, Resumen As Boolean
  
  Buscar = "": DETALLE = ""
  DETALLE = "Organizaciones Politicas "
  Personero = False
  Resumen = False
  
  If OptResumen(1).Value = True Then Resumen = True
  If OptPersonero(1).Value = True Then Personero = True
  
  If Val(Trim(LblIDTipoOrganizacion.Caption)) <> 0 Then
     Buscar = " AND Organizacion.idtipo = '" & Val(Trim(LblIDTipoOrganizacion.Caption)) & "' "
     DETALLE = DETALLE & LblTipoOrganizacion.Caption
  End If
  
  If Val(Trim(LblIDDistrito.Caption)) <> 0 Then
     Buscar = Buscar & " AND Ubigeo.ubidistrito = '" & Val(Trim(LblIDDistrito.Caption)) & "' "
  End If
  If Val(Trim(LblIDProvincia.Caption)) <> 0 Then
     Buscar = Buscar & " AND Ubigeo.ubiprovincia = '" & Val(Trim(LblIDProvincia.Caption)) & "' "
  End If
  
  If Val(Trim(LblIDRegion.Caption)) <> 0 Then
     Buscar = Buscar & " AND Ubigeo.ubiregion = '" & Val(Trim(LblIDRegion.Caption)) & "' "
  End If
  
  If Val(Trim(LblIdJurado.Caption)) <> 0 Then
     Buscar = Buscar & " AND Ubigeo.idjurado = '" & Val(Trim(LblIdJurado.Caption)) & "' "
  End If
  
  If Val(Trim(LblIDOrganizacion.Caption)) <> 0 Then
     Buscar = Buscar & " AND Organizacion.codigo = '" & Val(Trim(LblIDOrganizacion.Caption)) & "' "
  End If
       
  If OptProvicional(0).Value = True Then
     Buscar = Buscar & " AND (Organizacion.inscripcion = '1' OR Organizacion.inscripcion = '0')"
     DETALLE = DETALLE & " Definitivas"
    ElseIf OptProvicional(1).Value = True Then
     Buscar = Buscar & " AND Organizacion.inscripcion = '1' "
     DETALLE = DETALLE & " Definitivas"
    ElseIf OptProvicional(2).Value = True Then
     Buscar = Buscar & " AND Organizacion.inscripcion = '0' "
     DETALLE = DETALLE & " Provicionales"
  End If
    
  If OptTachado(0).Value = True Then
     Buscar = Buscar & " AND Organizacion.estado = '1' "
    ElseIf OptTachado(1).Value = True Then
     Buscar = Buscar & " AND Organizacion.estado = '0' "
    ElseIf OptTachado(2).Value = True Then
     Buscar = Buscar & " AND Organizacion.estado = '1' OR Organizacion.estado = '0' "
  End If
  
  If Trim(TxtDetalle.Text) <> "" Then
     DETALLE = TxtDetalle.Text
  End If
  
  If OptFormato(0).Value = True Then
     If CboEstadistica.ListIndex = 0 Then
        Call BasConsultaOrganizacion.PResumenRegion(Buscar, DETALLE)
      ElseIf CboEstadistica.ListIndex = 1 Then
        Call BasConsultaOrganizacion.PResumenJEE(Buscar, DETALLE)
     End If
   ElseIf OptFormato(1).Value = True Then
        Call BasConsultaOrganizacion.PUbicacion(Buscar, DETALLE, Resumen, Personero)
     
   ElseIf OptFormato(2).Value = True Then
     
     Call BasConsultaOrganizacion.PRepetido
     
   ElseIf OptFormato(3).Value = True Then
        Call BasConsultaOrganizacion.PResumenRegion(Buscar, DETALLE, True)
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

Private Sub CmdJurado_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Jurado"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIdJurado.Caption = TConsulta.ID
     LblJurado.Caption = TConsulta.NOMBRE
  End If
End Sub

Private Sub CmdOrganizacion_Click()
 
  
  Glo.CONSULTA = "Organizacion"
  
  TOrganizacion.Pin = False
  FrmBuscaOrganizacion.Show vbModal
  
  If TOrganizacion.Pin = True Then

     LblIDRegion.Caption = ""
     LblRegion.Caption = ""
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblIDDistrito.Caption = ""
     LblDistrito.Caption = ""

  
     LblIDOrganizacion.Caption = TOrganizacion.CODIGO
     LblOrganizacion.Caption = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
     LblOrganizacion.ToolTipText = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
    
     LblIDRegion.Caption = "" & TOrganizacion.IDREGION
     LblRegion.Caption = "" & TOrganizacion.REGION

     LblIDProvincia.Caption = "" & TOrganizacion.IDPROVINCIA
     LblProvincia.Caption = "" & TOrganizacion.PROVINCIA

     LblIDDistrito.Caption = "" & TOrganizacion.IDDISTRITO
     LblDistrito.Caption = "" & TOrganizacion.DISTRITO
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

  End If
  
End Sub

Private Sub CmdSalir_Click()
  Unload Me
End Sub




Private Sub CmdTipoOrganizacion_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "TipoOrganizacion"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDTipoOrganizacion.Caption = TConsulta.ID
     LblTipoOrganizacion.Caption = TConsulta.NOMBRE
  End If
End Sub

Private Sub Form_Load()
  CboEstadistica.AddItem "Region"
  CboEstadistica.AddItem "Jurado"
  CboEstadistica.ListIndex = 0
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Call Cerrar
End Sub





Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub



Private Sub LblJurado_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdJurado_Click
     ElseIf Button = 2 Then
       LblIdJurado.Caption = 0
       LblJurado.Caption = ""
    End If
End Sub

Private Sub LblOrganizacion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdOrganizacion_Click
     ElseIf Button = 2 Then
       LblIDOrganizacion.Caption = 0
       LblOrganizacion.Caption = ""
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

    End If
End Sub

Private Sub OptFormato_Click(Index As Integer)
  If OptFormato(0).Value = True Then
     CboEstadistica.Enabled = True
    Else
     CboEstadistica.Enabled = False
  End If
End Sub

