VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmPasienBaruNewRegis 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Pasien Baru"
   ClientHeight    =   7935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   18060
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmPasienBaruNewRegis.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7935
   ScaleWidth      =   18060
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   17520
      Top             =   360
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid dgAlamatPJ 
      Height          =   2295
      Left            =   9360
      TabIndex        =   124
      Top             =   3840
      Visible         =   0   'False
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   4048
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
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
            LCID            =   1057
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
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Frame frmKTP 
      Height          =   6615
      Left            =   2520
      TabIndex        =   121
      Top             =   840
      Visible         =   0   'False
      Width           =   12135
      Begin VB.PictureBox pbKTP 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5655
         Left            =   100
         ScaleHeight     =   5625
         ScaleWidth      =   11910
         TabIndex        =   123
         Top             =   240
         Width           =   11940
      End
      Begin VB.CommandButton cmdTutupFrameKTP 
         BackColor       =   &H008080FF&
         Caption         =   "Tutup"
         Height          =   495
         Left            =   10800
         Style           =   1  'Graphical
         TabIndex        =   122
         Top             =   6000
         Width           =   1215
      End
   End
   Begin VB.Frame frDataPasien 
      Caption         =   "Suggest Data Pasien"
      Height          =   6495
      Left            =   18240
      TabIndex        =   117
      Top             =   240
      Visible         =   0   'False
      Width           =   17895
      Begin VB.CommandButton cmdTutupSuggest 
         Caption         =   "Tutup"
         Height          =   615
         Left            =   15720
         TabIndex        =   119
         Top             =   5760
         Width           =   1815
      End
      Begin VB.CommandButton cmdRegistrasiSuggest 
         Caption         =   "Registrasi Pasien"
         Height          =   615
         Left            =   13800
         TabIndex        =   118
         Top             =   5760
         Width           =   1695
      End
      Begin MSDataGridLib.DataGrid dgDataPasien 
         Height          =   5175
         Left            =   120
         TabIndex        =   120
         Top             =   360
         Width           =   17655
         _ExtentX        =   31141
         _ExtentY        =   9128
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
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
               LCID            =   1057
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
               LCID            =   1057
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame framecarinamapasien 
      Caption         =   "Cari data Pasien:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   240
      TabIndex        =   112
      Top             =   2880
      Width           =   16335
      Begin VB.TextBox txtCariNamaPasien 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   1800
         TabIndex        =   115
         Top             =   240
         Visible         =   0   'False
         Width           =   2775
      End
      Begin VB.CommandButton cmdselesai 
         Caption         =   "Selesai"
         Height          =   375
         Left            =   15000
         TabIndex        =   113
         Top             =   3480
         Width           =   1215
      End
      Begin MSDataGridLib.DataGrid dgCariNamaPasien 
         Height          =   3135
         Left            =   240
         TabIndex        =   114
         Top             =   720
         Width           =   15975
         _ExtentX        =   28178
         _ExtentY        =   5530
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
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
               LCID            =   1057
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
               LCID            =   1057
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.Label Label6 
         Caption         =   "Nama Pasien"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   116
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin MSComDlg.CommonDialog commDialog 
      Left            =   3960
      Top             =   480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid dgDaftarBayiRSUD 
      Height          =   3015
      Left            =   6360
      TabIndex        =   111
      Top             =   -2400
      Visible         =   0   'False
      Width           =   5655
      _ExtentX        =   9975
      _ExtentY        =   5318
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   2
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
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
            LCID            =   1057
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
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dgAlamat 
      Height          =   2295
      Left            =   240
      TabIndex        =   110
      Top             =   3440
      Visible         =   0   'False
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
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
            LCID            =   1057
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
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dgPegawaiRSUD 
      Height          =   2775
      Left            =   120
      TabIndex        =   109
      Top             =   3960
      Visible         =   0   'False
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   4895
      _Version        =   393216
      AllowUpdate     =   -1  'True
      Appearance      =   0
      HeadLines       =   0
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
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
            LCID            =   1057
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
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dgKeluargaPegawai 
      Height          =   2775
      Left            =   2520
      TabIndex        =   108
      Top             =   3840
      Visible         =   0   'False
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   4895
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   2
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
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
            LCID            =   1057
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
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   2
      Left            =   0
      Top             =   720
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   600
      Top             =   720
   End
   Begin VB.TextBox txtNoCMIbu 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   390
      Left            =   0
      MaxLength       =   12
      TabIndex        =   103
      Top             =   840
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Frame Frame5 
      Caption         =   "Data Detail Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   8880
      TabIndex        =   80
      Top             =   1080
      Width           =   9135
      Begin VB.CheckBox chkRhesus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   1440
         TabIndex        =   20
         Top             =   600
         Width           =   495
      End
      Begin VB.ComboBox cboGD 
         Appearance      =   0  'Flat
         Height          =   330
         ItemData        =   "frmPasienBaruNewRegis.frx":0CCA
         Left            =   240
         List            =   "frmPasienBaruNewRegis.frx":0CDA
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   600
         Width           =   1095
      End
      Begin MSDataListLib.DataCombo dcPendidikan 
         Height          =   330
         Left            =   6960
         TabIndex        =   23
         Top             =   600
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcWarganegara 
         Height          =   330
         Left            =   6960
         TabIndex        =   27
         Top             =   1320
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcPekerjaan 
         Height          =   330
         Left            =   4560
         TabIndex        =   22
         Top             =   600
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcBahasa 
         Height          =   330
         Left            =   4560
         TabIndex        =   26
         Top             =   1320
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcstsPernikahan 
         Height          =   330
         Left            =   2400
         TabIndex        =   21
         Top             =   600
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         BackColor       =   8454016
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcAgama 
         Height          =   330
         Left            =   240
         TabIndex        =   24
         Top             =   1320
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         BackColor       =   8454016
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcSuku 
         Height          =   330
         Left            =   2400
         TabIndex        =   25
         Top             =   1320
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   8454016
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.ComboBox cboStsPernikahan 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   330
         ItemData        =   "frmPasienBaruNewRegis.frx":0CEB
         Left            =   2400
         List            =   "frmPasienBaruNewRegis.frx":0CED
         Style           =   2  'Dropdown List
         TabIndex        =   107
         Top             =   600
         Width           =   2055
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Bahasa"
         Height          =   210
         Left            =   4560
         TabIndex        =   102
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label Label46 
         AutoSize        =   -1  'True
         Caption         =   "Pekerjaan"
         Height          =   210
         Left            =   4560
         TabIndex        =   88
         Top             =   360
         Width           =   795
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         Caption         =   "Gol. Darah"
         Height          =   210
         Left            =   240
         TabIndex        =   87
         Top             =   360
         Width           =   840
      End
      Begin VB.Label lblRhesus 
         AutoSize        =   -1  'True
         Caption         =   "Rhesus"
         Height          =   210
         Left            =   1440
         TabIndex        =   86
         Top             =   360
         Width           =   570
      End
      Begin VB.Label Label43 
         AutoSize        =   -1  'True
         Caption         =   "Status Pernikahan"
         Height          =   210
         Left            =   2400
         TabIndex        =   85
         Top             =   360
         Width           =   1470
      End
      Begin VB.Label Label42 
         AutoSize        =   -1  'True
         Caption         =   "Agama / Kepercayaan"
         Height          =   210
         Left            =   240
         TabIndex        =   84
         Top             =   1080
         Width           =   1785
      End
      Begin VB.Label Label41 
         AutoSize        =   -1  'True
         Caption         =   "Suku Bangsa"
         Height          =   210
         Left            =   2400
         TabIndex        =   83
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         Caption         =   "Warga Negara"
         Height          =   210
         Left            =   6960
         TabIndex        =   82
         Top             =   1080
         Width           =   1155
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         Caption         =   "Pendidikan"
         Height          =   210
         Left            =   6960
         TabIndex        =   81
         Top             =   360
         Width           =   870
      End
   End
   Begin VB.Frame frpatient 
      Caption         =   "Penanggung Jawab Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3735
      Left            =   8880
      TabIndex        =   77
      Top             =   3000
      Width           =   9135
      Begin VB.TextBox txtNoRumahPJ 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   5040
         MaxLength       =   4
         TabIndex        =   34
         Top             =   1320
         Width           =   855
      End
      Begin VB.Timer Timer3 
         Enabled         =   0   'False
         Interval        =   1
         Left            =   4080
         Top             =   2520
      End
      Begin VB.CheckBox ChkCopyAlamatPasien 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Sama dengan alamat pasien"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   5520
         TabIndex        =   31
         Top             =   600
         Width           =   2775
      End
      Begin VB.TextBox txtTeleponPJ 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   6000
         MaxLength       =   15
         TabIndex        =   35
         Top             =   1320
         Width           =   2895
      End
      Begin VB.TextBox txtKodePosPJ 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   8040
         MaxLength       =   5
         TabIndex        =   37
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtAlamatPJ 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   240
         MaxLength       =   100
         TabIndex        =   32
         Top             =   1320
         Width           =   3855
      End
      Begin VB.TextBox txtPropinsiPJ 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4560
         TabIndex        =   91
         Top             =   2760
         Width           =   3375
      End
      Begin VB.TextBox txtKotaPJ 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         Enabled         =   0   'False
         Height          =   375
         Left            =   240
         TabIndex        =   90
         Top             =   2760
         Width           =   4215
      End
      Begin VB.TextBox txtKecamatanPJ 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4320
         TabIndex        =   89
         Top             =   2040
         Width           =   4575
      End
      Begin VB.TextBox txtKelurahanPJ 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   240
         TabIndex        =   36
         Top             =   2040
         Width           =   3975
      End
      Begin VB.TextBox txtNamaPJ 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   240
         MaxLength       =   50
         TabIndex        =   29
         Top             =   720
         Width           =   3135
      End
      Begin VB.CheckBox ChkIdemNama 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Diri Sendiri"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   7680
         TabIndex        =   28
         Top             =   120
         Width           =   1335
      End
      Begin MSMask.MaskEdBox meRTRWPJ 
         Height          =   330
         Left            =   4200
         TabIndex        =   33
         Top             =   1320
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   5
         Mask            =   "##/##"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcHubungan 
         Height          =   330
         Left            =   3480
         TabIndex        =   30
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "No Rumah"
         Height          =   210
         Left            =   5040
         TabIndex        =   101
         Top             =   1080
         Width           =   840
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         Caption         =   "Telepon"
         Height          =   210
         Left            =   6000
         TabIndex        =   99
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         Caption         =   "Kode Pos"
         Height          =   210
         Left            =   8040
         TabIndex        =   98
         Top             =   2520
         Width           =   765
      End
      Begin VB.Label lblRTRWPJ 
         AutoSize        =   -1  'True
         Caption         =   "RT/RW"
         Height          =   210
         Left            =   4200
         TabIndex        =   97
         Top             =   1080
         Width           =   585
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "Kelurahan"
         Height          =   210
         Left            =   240
         TabIndex        =   96
         Top             =   1800
         Width           =   795
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         Caption         =   "Kecamatan"
         Height          =   210
         Left            =   4320
         TabIndex        =   95
         Top             =   1800
         Width           =   900
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Propinsi"
         Height          =   210
         Left            =   4560
         TabIndex        =   94
         Top             =   2520
         Width           =   615
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Kota/Kabupaten"
         Height          =   210
         Left            =   240
         TabIndex        =   93
         Top             =   2520
         Width           =   1335
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Alamat Lengkap"
         Height          =   210
         Left            =   240
         TabIndex        =   92
         Top             =   1080
         Width           =   1305
      End
      Begin VB.Label Label38 
         AutoSize        =   -1  'True
         Caption         =   "Nama Penanggung Jawab"
         Height          =   210
         Left            =   240
         TabIndex        =   79
         Top             =   480
         Width           =   2115
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         Caption         =   "Hubungan"
         Height          =   210
         Left            =   3480
         TabIndex        =   78
         Top             =   480
         Width           =   840
      End
   End
   Begin VB.TextBox txtNoReservasi 
      Height          =   375
      Left            =   2400
      TabIndex        =   73
      Text            =   "txtNoReservasi"
      Top             =   1200
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtFormPengirim 
      Height          =   375
      Left            =   0
      TabIndex        =   72
      Text            =   "txtFormPengirim"
      Top             =   360
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtKdAntrian 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   7560
      MaxLength       =   15
      TabIndex        =   70
      Top             =   840
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.ComboBox cbojnsPrinter 
      Height          =   330
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   68
      Top             =   0
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   8880
      TabIndex        =   67
      Top             =   6720
      Width           =   9135
      Begin VB.CommandButton cmdRegMRS 
         Caption         =   "&Registrasi Pasien"
         Enabled         =   0   'False
         Height          =   495
         Left            =   2400
         TabIndex        =   42
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdTambah 
         Caption         =   "&Tambah"
         Height          =   495
         Left            =   720
         TabIndex        =   41
         Top             =   240
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.CommandButton cmdDetailPasien 
         Caption         =   "&Keluarga Pasien"
         Enabled         =   0   'False
         Height          =   495
         Left            =   4080
         TabIndex        =   43
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   7440
         TabIndex        =   45
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdSimpan 
         Caption         =   "&Simpan"
         Height          =   495
         Left            =   5760
         TabIndex        =   44
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame fraAlamatPas 
      Caption         =   "Alamat Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   0
      TabIndex        =   57
      Top             =   4560
      Width           =   8775
      Begin VB.TextBox txtNoRumah 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   5160
         MaxLength       =   4
         TabIndex        =   13
         Top             =   480
         Width           =   855
      End
      Begin VB.TextBox txtKelurahan 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   375
         Left            =   240
         TabIndex        =   15
         Top             =   1800
         Width           =   3735
      End
      Begin VB.TextBox txtKecamatan 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   375
         Left            =   4200
         TabIndex        =   16
         Top             =   1800
         Width           =   4335
      End
      Begin VB.TextBox txtKota 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   375
         Left            =   240
         TabIndex        =   17
         Top             =   2520
         Width           =   3735
      End
      Begin VB.TextBox txtPropinsi 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4200
         TabIndex        =   76
         Top             =   2520
         Width           =   3375
      End
      Begin VB.CheckBox chkLuarKota 
         Caption         =   "Luar Kota"
         Height          =   255
         Left            =   1800
         TabIndex        =   75
         Top             =   0
         Width           =   1095
      End
      Begin VB.TextBox txtTelepon 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   390
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   14
         Top             =   480
         Width           =   2415
      End
      Begin VB.TextBox txtKodePos 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   7680
         MaxLength       =   5
         TabIndex        =   18
         Top             =   2520
         Width           =   855
      End
      Begin VB.TextBox txtAlamat 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   990
         Left            =   240
         MaxLength       =   100
         TabIndex        =   11
         Top             =   480
         Width           =   3855
      End
      Begin MSMask.MaskEdBox meRTRW 
         Height          =   390
         Left            =   4200
         TabIndex        =   12
         Top             =   480
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   688
         _Version        =   393216
         Appearance      =   0
         BackColor       =   8454016
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "No Rumah"
         Height          =   210
         Left            =   5160
         TabIndex        =   100
         Top             =   240
         Width           =   840
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Telepon"
         Height          =   210
         Left            =   6120
         TabIndex        =   65
         Top             =   240
         Width           =   675
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Kode Pos"
         Height          =   210
         Left            =   7680
         TabIndex        =   64
         Top             =   2280
         Width           =   765
      End
      Begin VB.Label lblRTRW 
         AutoSize        =   -1  'True
         Caption         =   "RT/RW"
         Height          =   210
         Left            =   4200
         TabIndex        =   63
         Top             =   240
         Width           =   585
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Kelurahan (Desa)"
         Height          =   210
         Left            =   240
         TabIndex        =   62
         Top             =   1560
         Width           =   1395
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Kecamatan"
         Height          =   210
         Left            =   4200
         TabIndex        =   61
         Top             =   1560
         Width           =   900
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Propinsi"
         Height          =   210
         Left            =   4200
         TabIndex        =   60
         Top             =   2280
         Width           =   615
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Kota (Kabupaten)"
         Height          =   210
         Left            =   240
         TabIndex        =   59
         Top             =   2280
         Width           =   1470
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Alamat Lengkap"
         Height          =   210
         Left            =   240
         TabIndex        =   58
         Top             =   240
         Width           =   1305
      End
   End
   Begin VB.Frame fraPasien 
      Caption         =   "Data Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   0
      TabIndex        =   10
      Top             =   2040
      Width           =   8775
      Begin VB.CommandButton cmdShowKTP 
         BackColor       =   &H0000FFFF&
         Caption         =   "Tampilkan Foto KTP"
         Height          =   495
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   105
         Top             =   1920
         Width           =   1935
      End
      Begin VB.CommandButton cmdUploadKTP 
         Caption         =   "Upload Foto KTP"
         Height          =   495
         Left            =   6600
         TabIndex        =   104
         Top             =   1920
         Width           =   1935
      End
      Begin VB.TextBox txtNamaPasien 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   390
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   5
         Top             =   600
         Width           =   3975
      End
      Begin VB.CheckBox chkCariBayi 
         Caption         =   "Cari Ortu Bayi"
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   360
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.ComboBox cboNamaDepan 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   390
         ItemData        =   "frmPasienBaruNewRegis.frx":0CEF
         Left            =   240
         List            =   "frmPasienBaruNewRegis.frx":0D08
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtNoIdentitas 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   5760
         MaxLength       =   20
         TabIndex        =   6
         Top             =   600
         Width           =   2895
      End
      Begin VB.TextBox txtHari 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   7920
         MaxLength       =   2
         TabIndex        =   40
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txtBulan 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   7200
         MaxLength       =   2
         TabIndex        =   39
         Top             =   1320
         Width           =   615
      End
      Begin VB.ComboBox cboJnsKelaminPasien 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   360
         ItemData        =   "frmPasienBaruNewRegis.frx":0D32
         Left            =   240
         List            =   "frmPasienBaruNewRegis.frx":0D3C
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox txtTempatLahir 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FF80&
         Height          =   390
         Left            =   1680
         MaxLength       =   25
         TabIndex        =   8
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox txtTahun 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   6480
         MaxLength       =   3
         TabIndex        =   38
         Top             =   1320
         Width           =   615
      End
      Begin VB.CheckBox chkCariNamaPasien 
         Caption         =   "Cari Nama"
         Height          =   255
         Left            =   4560
         TabIndex        =   74
         Top             =   360
         Width           =   1095
      End
      Begin MSMask.MaskEdBox meTglLahir 
         Height          =   390
         Left            =   4800
         TabIndex        =   9
         Top             =   1320
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   688
         _Version        =   393216
         ClipMode        =   1
         Appearance      =   0
         BackColor       =   8454016
         HideSelection   =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd-mmm-yy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Image imgNIK 
         Height          =   420
         Left            =   8280
         Picture         =   "frmPasienBaruNewRegis.frx":0D56
         ToolTipText     =   "PENCARIAN DUKCAPIL"
         Top             =   600
         Visible         =   0   'False
         Width           =   420
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Nama Depan"
         Height          =   210
         Left            =   240
         TabIndex        =   66
         Top             =   360
         Width           =   1035
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Bulan"
         Height          =   210
         Left            =   7200
         TabIndex        =   56
         Top             =   1080
         Width           =   435
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Hari"
         Height          =   210
         Left            =   7920
         TabIndex        =   55
         Top             =   1080
         Width           =   300
      End
      Begin VB.Label lblNamaPasien 
         AutoSize        =   -1  'True
         Caption         =   "Nama Lengkap"
         Height          =   210
         Left            =   1680
         TabIndex        =   54
         Top             =   360
         Width           =   1200
      End
      Begin VB.Label lblJnsKlm 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Kelamin"
         Height          =   210
         Left            =   240
         TabIndex        =   53
         Top             =   1080
         Width           =   1065
      End
      Begin VB.Label lblTmpLhr 
         AutoSize        =   -1  'True
         Caption         =   "Tempat Lahir"
         Height          =   210
         Left            =   1680
         TabIndex        =   52
         Top             =   1080
         Width           =   1080
      End
      Begin VB.Label lblTglLhr 
         AutoSize        =   -1  'True
         Caption         =   "Tanggal Lahir"
         Height          =   210
         Left            =   4920
         TabIndex        =   51
         Top             =   1080
         Width           =   1080
      End
      Begin VB.Label lblumur 
         AutoSize        =   -1  'True
         Caption         =   "Tahun"
         Height          =   210
         Left            =   6480
         TabIndex        =   50
         Top             =   1080
         Width           =   525
      End
      Begin VB.Label lblGolDrh 
         AutoSize        =   -1  'True
         Caption         =   "No. Identitas (KTP/SIM/...)"
         Height          =   210
         Left            =   5760
         TabIndex        =   49
         Top             =   360
         Width           =   2235
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   46
      Top             =   1080
      Width           =   8775
      Begin VB.CheckBox chkNoCM 
         Caption         =   "No. CM"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   69
         Top             =   220
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CheckBox chkPegawaiToPasien 
         Caption         =   "Pegawai RS / Keluarga Pegawai"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5640
         TabIndex        =   1
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cboPegawaiToPasien 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   5640
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   480
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.TextBox txtNoCM 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   390
         Left            =   3120
         MaxLength       =   12
         TabIndex        =   0
         Top             =   480
         Width           =   2415
      End
      Begin MSComCtl2.DTPicker dtpTglPendaftaran 
         Height          =   330
         Left            =   240
         TabIndex        =   125
         Top             =   480
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd MMM yyyy HH:mm"
         Format          =   137494529
         CurrentDate     =   36494
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "No. CM"
         Height          =   210
         Left            =   3120
         TabIndex        =   48
         Top             =   0
         Visible         =   0   'False
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Pendaftaran"
         Height          =   210
         Left            =   240
         TabIndex        =   47
         Top             =   240
         Width           =   1365
      End
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   0
      TabIndex        =   106
      Top             =   0
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   661
      _Version        =   393216
      Format          =   137494529
      CurrentDate     =   43731
   End
   Begin MSWinsockLib.Winsock ws1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSComctlLib.StatusBar stbInformasi 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   126
      Top             =   7560
      Width           =   18060
      _ExtentX        =   31856
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   10583
            Text            =   "Cetak Kartu (F1)"
            TextSave        =   "Cetak Kartu (F1)"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   10583
            Text            =   "Cetak Label Pasien (F7)"
            TextSave        =   "Cetak Label Pasien (F7)"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   10583
            Text            =   "Cari Pasien (F3)"
            TextSave        =   "Cari Pasien (F3)"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmPasienBaruNewRegis.frx":479C
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   16440
      Picture         =   "frmPasienBaruNewRegis.frx":715D
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Kode Antrian"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4320
      TabIndex        =   71
      Top             =   840
      Visible         =   0   'False
      Width           =   3105
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmPasienBaruNewRegis.frx":7EE5
      Stretch         =   -1  'True
      Top             =   0
      Width           =   16455
   End
End
Attribute VB_Name = "frmPasienBaruNewRegis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim Barcode39 As clsBarCode39
Dim subPrinterZebra As Printer
Dim x As String
Dim sIdPegawai As String
Dim sNoUrut As String
Dim sNoUrutBayiLahir As String
Dim sKdHubungan As String
Dim vTampil As Boolean
Dim vcektanggaLahir As Boolean
Dim HitungTanggalFromDatePicker As Boolean
Dim j As Integer

Dim strTutup As Boolean
Dim varPropinsi As String
Dim varKota As String
Dim varKecamatan As String
Dim varKelurahan As String

Dim varkdPropinsi As String
Dim varkdKota As String
Dim varkdKecamatan As String
Dim varkdKelurahan As String
Dim ValNoCM As Boolean
Dim bolstrpasien As Boolean

Dim strCrAlamat As String

Dim strkdHubungan As String
Public OpenBy As String '//yayang.agus = refresh grid reservasi
Dim iCari As Integer

' untuk pengaturan agar saat cursor diarahkan menjadi icon tangan oleh RZ : 24/09/2019
Private Declare Function LoadCursor Lib "user32.dll" Alias "LoadCursorA" (ByVal hinstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32.dll" (ByVal hCursor As Long) As Long
Private Const IDC_Hand As Long = 32649
Private Type CursorTangan
cursor As Long
End Type
Dim Hand As CursorTangan
' ---------------------------------- END ----------------------------------

Private Function SimpanConvertPegawaiToPasien() As Boolean
    On Error GoTo hell_
    SimpanConvertPegawaiToPasien = True
    strSQL = "insert into ConvertPegawaiToPasien values('" & sIdPegawai & "','" & txtNoCM & "','" & sKdHubungan & "','" & sNoUrut & "')"
    dbConn.Execute strSQL
    Exit Function
hell_:
    SimpanConvertPegawaiToPasien = False
    msubPesanError
End Function

'Private Function ConvertPasienToBayiLahir() As Boolean
'    On Error GoTo hell_
'    ConvertPasienToBayiLahir = True
'    strSQL = "insert into ConvertPasienToBayiLahir values('" & txtNoCM & "','" & sNoUrutBayiLahir & "')"
'    dbConn.Execute strSQL
'    Exit Function
'hell_:
'    ConvertPasienToBayiLahir = False
'    msubPesanError
'End Function

Private Function MappingbayiLahir() As Boolean
On Error GoTo hell_
    MappingbayiLahir = True
    strSQL = "insert into MappingBayiLahir values('" & txtNoCMIbu.Text & "','" & txtNoCM.Text & "')"
    dbConn.Execute strSQL
    Exit Function
hell_:
    MappingbayiLahir = False
    msubPesanError
End Function

Private Sub cboGD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        chkRhesus.SetFocus
    End If
    
End Sub

Private Sub cboNamaDepan_LostFocus()
    If cboNamaDepan.Text = "Bayi" Then
            cboJnsKelaminPasien.Enabled = True
            'cboJnsKelaminPasien.Text = "Perempuan"
            chkCariNamaPasien.Enabled = False
            If MsgBox("Ingin mendaftarkan bayi yang lahir di RSUD dr. Kanujoso Djatiwibowo?", vbYesNo + vbQuestion, "Konfirmasi") = vbNo Then
                chkCariBayi.Visible = False
                chkCariBayi.value = vbUnchecked
                If (txtNamaPasien.Enabled = True And txtNamaPasien.Visible = True) Then
                    txtNamaPasien.SetFocus
                End If
            Else
                chkCariBayi.Visible = True
              '  chkCariNamaPasien.Enabled = False
                chkCariBayi.value = vbChecked
                If (txtNamaPasien.Enabled = True And txtNamaPasien.Visible = True) Then
                    txtNamaPasien.SetFocus
                End If
            End If
        End If
End Sub

Private Sub cboStsPernikahan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dcPekerjaan.SetFocus
    End If
End Sub

Private Sub chkCariNamaPasien_Click()
    If chkCariNamaPasien.value = vbChecked Then
'        framecarinamapasien.Visible = True
'        framecarinamapasien.Top = 4320
'        framecarinamapasien.Left = 0
        txtNamaPasien.SetFocus
        vTampil = True
        
        Call CariPasien
    Else
        framecarinamapasien.Visible = False
        vTampil = False
    End If
End Sub

Private Sub ChkCopyAlamatPasien_Click()

    If ChkCopyAlamatPasien.value = 1 Then
        txtAlamatPJ.Text = txtAlamat.Text
'        txtTeleponPJ.Text = txtTelepon.Text
        txtKelurahanPJ.Text = txtKelurahan.Text
        txtKotaPJ.Text = txtKota.Text
        txtKecamatanPJ.Text = txtKecamatan.Text
        txtPropinsiPJ.Text = txtPropinsi.Text
        txtKodePosPJ.Text = txtKodePos.Text
        meRTRWPJ.Text = meRTRW.Text
        txtNoRumahPJ.Text = txtNoRumah.Text
    Else
        txtAlamatPJ.Text = ""
        txtTeleponPJ.Text = ""
        txtKelurahanPJ.Text = ""
        txtAlamatPJ.Text = ""
        txtKotaPJ.Text = ""
        txtKecamatanPJ.Text = ""
        txtPropinsiPJ.Text = ""
        txtKodePosPJ.Text = ""
        meRTRWPJ.Text = "00/00"
        txtNoRumahPJ.Text = ""
    End If
End Sub

Private Sub ChkIdemNama_Click()
If ChkIdemNama.value = Checked Then
    txtNamaPJ.Text = txtNamaPasien.Text
    txtKelurahanPJ.Text = txtKelurahan.Text
    txtAlamatPJ.Text = txtAlamat.Text
    txtKotaPJ.Text = txtKota.Text
    txtKecamatanPJ.Text = txtKecamatan.Text
    txtPropinsiPJ.Text = txtPropinsi.Text
    txtKodePosPJ.Text = txtKodePos.Text
    txtTeleponPJ.Text = txtTelepon.Text
    txtNoRumahPJ.Text = txtNoRumah.Text
    meRTRWPJ.Text = meRTRW.Text
    dcHubungan.BoundText = "17"
    dcHubungan.Text = "Lain-lain"
    strkdHubungan = "17"
Else
    txtNamaPJ.Text = ""
    txtKelurahanPJ.Text = ""
    txtAlamatPJ.Text = ""
    txtKotaPJ.Text = ""
    txtKecamatanPJ.Text = ""
    txtPropinsiPJ.Text = ""
    txtKodePosPJ.Text = ""
    txtTeleponPJ.Text = ""
    meRTRWPJ.Text = "__/__"
    dcHubungan.Text = ""
    dcHubungan.BoundText = ""
End If
End Sub

Private Sub chkRhesus_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        cboStsPernikahan.SetFocus
    End If
End Sub

Private Sub cmdRegistrasiSuggest_Click()
'    With frmRegistrasiRJPenunjang
'        .Show
'        .txtNoCM.Text = dgDataPasien.Columns("NoCM").value
'        Call .txtNoCM_KeyPress(13)
'    End With
'    Unload Me
'    Unload frmDetailPasien
'    Exit Sub
End Sub

Private Sub cmdSelesai_Click()
    strPasien = "Lama"
    bolstrpasien = True
    If txtNamaPasien.Text = "" Then Exit Sub
'    If dgCariNamaPasien.ApproxCount = 0 Then
'        MsgBox "Tidak ada nama pasien yang dipilih", vbCritical
'        Exit Sub
'    End If
    
    framecarinamapasien.Visible = False
    chkCariNamaPasien.value = vbUnchecked
    cmdSimpan.Enabled = False
    If txtFormPengirim.Text = Me.Name Then
        With frmRegistrasiRJPenunjang
            .Show
            '.txtNoCM.Text = dgCariNamaPasien.Columns("NoCM")
        '                    Call .txtNoCM_KeyPress(13)
        End With
    End If
    
    Unload Me

End Sub

Private Sub cmdShowKTP_Click()
On Error GoTo hah
    If StrSelectedFileLocation = "" Or StrSelectedFileLocation = Null Then MsgBox "Tidak ada gambar yang dipilih", vbInformation: Exit Sub
    Call TampilkanFileKePictureBox(pbKTP, 4100, 6900, StrSelectedFileLocation)
    frmKTP.Visible = True
Exit Sub
hah:
    Call msubPesanError
End Sub

Private Sub cmdTutupFrameKTP_Click()
     frmKTP.Visible = False
End Sub

Private Sub cmdTutupSuggest_Click()
    frDataPasien.Visible = False
End Sub

Private Sub cmdUploadKTP_Click()
On Error GoTo hah
    Call OpenFileLokal(commDialog)
    Exit Sub
hah:
    Call msubPesanError
End Sub

'Private Sub dcAgama_GotFocus()
'    On Error GoTo errLoad
'    Dim tempKode As String
'
'    tempKode = dcAgama.BoundText
''    strSQL = "SELECT Agama FROM Agama where StatusEnabled='1' Order By Agama"
''    Set rs = Nothing
''    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
''    Set dcAgama.RowSource = rs
''    dcAgama.ListField = rs.Fields(0).Name
''    Set rs = Nothing
'    Call msubDcSource(dcAgama, rs, "SELECT Agama,Agama FROM Agama where StatusEnabled='1' Order By Agama")
'    dcAgama.BoundText = tempKode
'
'    Exit Sub
'errLoad:
'    Call msubPesanError
'End Sub

Private Sub dcAgama_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        dcSuku.SetFocus
    End If
End Sub

Private Sub dcBahasa_GotFocus()
    On Error GoTo errLoad
    Dim tempKode As String
    tempKode = dcBahasa.BoundText
    strSQL = "SELECT Bahasa FROM Bahasa where StatusEnabled='1' Order By Bahasa"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcBahasa.RowSource = rs
    dcBahasa.ListField = rs.Fields(0).Name
    Set rs = Nothing
    dcBahasa.BoundText = tempKode
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcHubungan_GotFocus()
    
    'Naha ieu teu make KodeHubungan(Hubungan) nyeulek na?
'    strSQL = "SELECT NamaHubungan FROM HubunganKeluarga where StatusEnabled='1'"

    'Diganti ku urg jadi kieu weh
    strSQL = "SELECT Hubungan,NamaHubungan FROM HubunganKeluarga where StatusEnabled='1'"
    Call msubDcSource(dcHubungan, rs, strSQL)
'    Set rs = Nothing
'    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
'    Set dcHubungan.RowSource = rs
'    dcHubungan.ListField = rs.Fields(0).Name
'    Set rs = Nothing
End Sub

Private Sub dcHubungan_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        txtTeleponPJ.SetFocus
    End If
End Sub

Private Sub dcHubungan_LostFocus()
    strkdHubungan = dcHubungan.BoundText
End Sub

Private Sub dcPekerjaan_GotFocus()
    On Error GoTo errLoad
    Dim tempKode As String

    tempKode = dcPekerjaan.BoundText
    strSQL = "SELECT Pekerjaan FROM Pekerjaan where StatusEnabled='1' Order By Pekerjaan"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcPekerjaan.RowSource = rs
    dcPekerjaan.ListField = rs.Fields(0).Name
    Set rs = Nothing
    dcPekerjaan.BoundText = tempKode

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcPekerjaan_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        dcAgama.SetFocus
    End If
End Sub

Private Sub dcPendidikan_GotFocus()
    On Error GoTo errLoad
    Dim tempKode As String

    tempKode = dcPendidikan.BoundText
    strSQL = "SELECT Pendidikan FROM Pendidikan where StatusEnabled='1' order By Pendidikan"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcPendidikan.RowSource = rs
    dcPendidikan.ListField = rs.Fields(0).Name
    Set rs = Nothing
    dcPendidikan.BoundText = tempKode

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcPendidikan_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        dcWarganegara.SetFocus
    End If
End Sub

Private Sub dcstsPernikahan_GotFocus()
    On Error GoTo errLoad
    Dim tempKode As String

    tempKode = dcstsPernikahan.BoundText
    strSQL = "SELECT StatusPerkawinan FROM StatusPerkawinan where StatusEnabled='1' Order By StatusPerkawinan"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcstsPernikahan.RowSource = rs
    dcstsPernikahan.ListField = rs.Fields(0).Name
    Set rs = Nothing
    dcstsPernikahan.BoundText = tempKode
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcstsPernikahan_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        dcstsPernikahan.SetFocus
    End If
End Sub

Private Sub dcSuku_Change()
If dcSuku.MatchedWithList = False Then
    tempKode = dcSuku.BoundText
    strSQL = "SELECT Suku FROM Suku where StatusEnabled='1' and Suku like '%" & dcSuku.Text & "%' Order By Suku"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcSuku.RowSource = rs
    If rs.EOF = True Then Exit Sub
    dcSuku.ListField = rs.Fields(0).Name
    Set rs = Nothing
    dcSuku.BoundText = tempKode
End If
End Sub

Private Sub dcSuku_GotFocus()
    On Error GoTo errLoad
    Dim tempKode As String
    tempKode = dcSuku.BoundText
    strSQL = "SELECT Suku FROM Suku where StatusEnabled='1' Order By Suku"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcSuku.RowSource = rs
    dcSuku.ListField = rs.Fields(0).Name
    Set rs = Nothing
    dcSuku.BoundText = tempKode

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcSuku_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        dcPendidikan.SetFocus
    End If
End Sub

Private Sub dcWarganegara_GotFocus()
    strSQL10 = "select KdNegara,NamaNegara from Negara where StatusEnabled=1 order by NamaNegara"
    Call msubDcSource(dcWarganegara, rs2, strSQL10)
End Sub

Private Sub dcWarganegara_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        txtNamaPJ.SetFocus
    End If
End Sub

Private Sub dgAlamat_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgAlamat
    WheelHook.WheelHook dgAlamat
End Sub

Private Sub dgAlamat_DblClick()
    Call dgAlamat_KeyPress(13)
End Sub

Private Sub dgAlamat_KeyPress(KeyAscii As Integer)
    
    If dgAlamat.ApproxCount = 0 Then Exit Sub
    If KeyAscii = 13 Then
        vTampil = False
        With dgAlamat
            If strCrAlamat = "KEL" Then
                txtKelurahan.Text = .Columns("NamaKelurahan")
                txtKecamatan.Text = .Columns("NamaKecamatan")
                txtKota.Text = .Columns("NamaKotaKabupaten")
                txtPropinsi.Text = .Columns("NamaPropinsi")
                txtKodePos.Text = .Columns("KodePos")
            ElseIf strCrAlamat = "KEC" Then
                txtKecamatan.Text = .Columns("NamaKecamatan")
                txtKota.Text = .Columns("NamaKotaKabupaten")
                txtPropinsi.Text = .Columns("NamaPropinsi")
                txtKodePos.Text = .Columns("KodePos")
            ElseIf strCrAlamat = "KOTA" Then
                txtKota.Text = .Columns("NamaKotaKabupaten")
                txtPropinsi.Text = .Columns("NamaPropinsi")
                txtKodePos.Text = .Columns("KodePos")
            End If
        End With
        dgAlamat.Visible = False
        vTampil = True
        
'        txtKodePos.SetFocus
        Timer1.Enabled = True
        
    End If
    If KeyAscii = 27 Then
        dgAlamat.Visible = False
        If strCrAlamat = "KEL" Then
            txtKelurahan.SetFocus
        ElseIf strCrAlamat = "KEC" Then
            txtKecamatan.SetFocus
        ElseIf strCrAlamat = "KOTA" Then
            txtKota.SetFocus
        End If
    End If
End Sub

Private Sub dgAlamatPJ_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgAlamatPJ
    WheelHook.WheelHook dgAlamatPJ
End Sub

Private Sub dgAlamatPJ_DblClick()
Call dgAlamatPJ_KeyPress(13)
End Sub
Private Sub dgAlamatPJ_KeyPress(KeyAscii As Integer)

    If dgAlamatPJ.ApproxCount = 0 Then Exit Sub
    If KeyAscii = 13 Then
        vTampil = False
        With dgAlamatPJ
            txtKelurahanPJ.Text = .Columns("NamaKelurahan")
            txtKecamatanPJ.Text = .Columns("NamaKecamatan")
            txtKotaPJ.Text = .Columns("NamaKotaKabupaten")
            txtPropinsiPJ.Text = .Columns("NamaPropinsi")
            txtKodePosPJ.Text = .Columns("KodePos")
        End With
        dgAlamatPJ.Visible = False
        vTampil = True
        
        Timer3.Enabled = True
'        txtKodePosPJ.SetFocus
    End If
    If KeyAscii = 27 Then
        dgAlamatPJ.Visible = False
        txtKelurahanPJ.SetFocus
    End If
End Sub

Private Sub dgCariNamaPasien_DblClick()
On Error GoTo errLoad
'        txtStock.Text = IIf(dgCariNamaPasien.Columns("JmlStok").value = "", "0", dgObatAlkes.Columns("JmlStok").value)
'        txtNoCM.Text = dgCariNamaPasien.Columns(0).value
'        txtNamaPasien.Text = dgCariNamaPasien.Columns(1).value
'        meTglLahir.Text = dgCariNamaPasien.Columns(3).value
'        txtCariNamaPasien.Text = ""
'        chkCariNamaPasien.value = vbUnchecked
'        framecarinamapasien.Visible = False
'    Exit Sub
'
'
'
'
''    End If
''    dgObatAlkes.Visible = False
''    txtJumlah.Text = 1
''    txtJumlah.SetFocus
''    txtJumlah.SelStart = 0
''    txtJumlah.SelLength = Len(txtJumlah)
    
    If dgCariNamaPasien.ApproxCount <> 0 Then
        cmdSelesai_Click
    End If
    
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dgCariNamaPasien_KeyPress(KeyAscii As Integer)
    On Error GoTo duaDuaLima
        
    If KeyAscii = 13 Then
        If dgCariNamaPasien.ApproxCount <> 0 Then
            KeyAscii = 0
            cmdSelesai_Click
        End If
    End If
    
    Exit Sub
duaDuaLima:
Call msubPesanError
End Sub

Private Sub dgDaftarBayiRSUD_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgDaftarBayiRSUD
    WheelHook.WheelHook dgDaftarBayiRSUD
End Sub

Private Sub dgDataPasien_DblClick()
'    If (mstrKdRuanganLogin = strKdRuanganRekamMedis) Then
'        If MsgBox("Pasien mau ke RAWAT JALAN atau PENUNJANG ?", vbQuestion + vbYesNo, "Konfirmasi") = vbYes Then
'            With frmRegistrasiRJPenunjang
'                .Show
'                .txtNoCM.Text = dgDataPasien.Columns("NoCM").value
'                Call .txtNoCM_KeyPress(13)
'            End With
'        Else
'            With frmRegistrasiAll
'                .Show
'                .txtNoCM.Text = dgDataPasien.Columns("NoCM").value
'                Call .txtNoCM_KeyPress(13)
'
'            End With
'        End If
'    ElseIf mstrKdRuanganLogin = strKdRuanganRegistrasiIGD Then
'        With frmRegistrasiAll
'                .Show
'                .txtNoCM.Text = dgDataPasien.Columns("NoCM").value
'                Call .txtNoCM_KeyPress(13)
'
'            End With
'    ElseIf mstrKdRuanganLogin = strKdRuanganRegistrasiRI Then
'        With frmRegistrasiRI
'                .Show
'                .txtNoCM.Text = dgDataPasien.Columns("NoCM").value
'                Call .txtNoCM_KeyPress(13)
'
'            End With
'    ElseIf mstrKdRuanganLogin = strKdRuanganRegistrasiPenunjang Or mstrKdRuanganLogin = StrKdRuanganRegistrasiRJ Then
'        With frmRegistrasiRJPenunjang
'                .Show
'                .txtNoCM.Text = dgDataPasien.Columns("NoCM").value
'                Call .txtNoCM_KeyPress(13)
'            End With
'    End If
'    Unload Me
'    Unload frmDetailPasien
'    Exit Sub
End Sub

Private Sub dgKeluargaPegawai_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgKeluargaPegawai
    WheelHook.WheelHook dgKeluargaPegawai
End Sub

Private Sub dgPegawaiRSUD_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgPegawaiRSUD
    WheelHook.WheelHook dgPegawaiRSUD
End Sub

Private Sub Frame3_DragDrop(Source As Control, x As Single, Y As Single)

End Sub

Private Sub Image4_Click()
    Call ValidateKartuPesertaNIK
End Sub

Private Sub imgNIK_Click()
On Error GoTo balik
If Len(txtNoIdentitas.Text) = 0 Then MsgBox "Identias pasien tidak boleh kosong.", vbExclamation: Exit Sub
strSQL = "select * from pasien where NoIdentitas  ='" & txtNoIdentitas.Text & "'  AND ISNUMERIC(left(NoCM,1))=1"
Call msubRecFO(rs, strSQL)
    If rs.EOF = True Then
        Call ValidateKartuPesertaNIK
    Else
        MsgBox "NIK ini sudah memiliki No. Rekamedis  : " & rs("NoCm").value, vbExclamation
        'txtNoCM.Text = rs("nocm").value
        Exit Sub
    End If
balik:
    
End Sub

Private Sub imgNIK_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    SetCursor Hand.cursor
End Sub

Private Sub meRTRW_GotFocus()
    meRTRW.Text = "__/__"
    meRTRW.Mask = "##/##"
End Sub

Private Sub meRTRWPJ_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
'        txtTeleponPJ.SetFocus
        txtNoRumahPJ.SetFocus
    End If
End Sub

Private Sub Timer1_Timer()
    txtKodePos.SetFocus
    Timer1.Enabled = False
End Sub

Private Sub Timer2_Timer()
    cboNamaDepan.SetFocus
    Timer2.Enabled = False
End Sub

Private Sub Timer3_Timer()
    txtKodePosPJ.SetFocus
    Timer3.Enabled = False
End Sub

Private Sub txtAlamatPJ_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        meRTRWPJ.SetFocus
    End If
End Sub

'Private Sub meTglLahir_Change()
'If txtFormPengirim.Text <> "frmDaftarReservasiPasien" Then
'   If vcektanggaLahir = False Then Exit Sub
'End If
'    If meTglLahir.Text = "__/__/____" Then
'        txtTahun.SetFocus
'        Exit Sub
'    End If
'    If funcCekValidasiTgl("TglLahir", meTglLahir) = "NoErr" Then
'        Call subYearOldCount(Format(meTglLahir.Text, "yyyy/mm/dd"))
'        txtTahun.Text = YOC_intYear
'        txtBulan.Text = YOC_intMonth
'        txtHari.Text = YOC_intDay
'
'        If strPasien = "Lama" Or strPasien = "View" Or strPasien = "LamaReg" Then Exit Sub
'        txtAlamat.SetFocus
'        If (CCur(txtTahun.Text) = 0 And CCur(txtBulan.Text) = 0 And CCur(txtHari.Text) <= 28) Then
'            cboNamaDepan.Text = "Bayi"
'        ElseIf (CCur(txtTahun.Text) < 14 And CCur(txtBulan.Text) <= 12 And CCur(txtHari.Text) <= 31) Or (CCur(txtTahun.Text) = 14 And CCur(txtBulan.Text) = 0 And CCur(txtHari.Text) <= 2) Then
'            cboNamaDepan.Text = "An."
'        End If
'    Else
'        txtTahun.Text = ""
'        txtBulan.Text = ""
'        txtHari.Text = ""
'    End If

'End Sub


Private Sub txtCariNamaPasien_Change()
'strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu " & _
'             "FROM         Pasien INNER JOIN " & _
'             "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where NamaLengkap Like '%" & txtCariNamaPasien & "%' "
        strSQL = "SELECT TOP 100 Pasien.NoCM , Pasien.NamaLengkap , Pasien.JenisKelamin AS JK , Pasien.TglLahir , DetailPasien.NamaIbu , Alamat " & _
                        "FROM Pasien " & _
                        "INNER JOIN DetailPasien ON Pasien.NoCM = DetailPasien.NoCM " & _
                        "WHERE (NamaLengkap LIKE '%" & txtNamaPasien.Text & "%') ORDER BY NamaLengkap "
             Set rs = Nothing
             rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
       ' Call msubRecFO(rs, strSQL)
        Set dgCariNamaPasien.DataSource = rs
        With dgCariNamaPasien
            .Columns(0).Width = 1000
            .Columns(0).Caption = "NoCM"
            .Columns(1).Width = 2500
            .Columns(1).Caption = "Nama Lengkap"
            .Columns(2).Width = 500
            .Columns(2).Caption = "JK"
            .Columns(3).Width = 1200
            .Columns(3).Caption = "Tgl Lahir"
            .Columns(4).Width = 2500
            .Columns(4).Caption = "Nama Ibu"
        
        End With
 
End Sub

Private Sub txtCariNamaPasien_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
     
        Case vbKeyEscape
            framecarinamapasien.Visible = False
            chkCariNamaPasien.value = vbUnchecked
            txtNamaPasien.SetFocus
            
    End Select
End Sub

Private Sub txtIbuKandung_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
  '  If KeyAscii = 13 Then txtAlamat.SetFocus
     If KeyAscii = 13 Then
        If cmdSimpan.Enabled = True Then cmdSimpan.SetFocus Else cmdTutup.SetFocus
    End If
    
    Call SetKeyPressToChar(KeyAscii)
End Sub

Private Sub txtKdAntrian_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dtpTglPendaftaran.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtKdAntrian_LostFocus()
    On Error GoTo hell_
'    If AntrianForDataPasien = False Then
'        If txtKdAntrian.Text = "" Then MsgBox "Isi Kode Antrian Pasien!!", vbInformation, "Validasi": txtKdAntrian.SetFocus: Exit Sub
'        If Update_AntrianPasienRegistrasi(txtKdAntrian.Text, 0, 0, 0, 0, 0, "PROSES") = False Then Exit Sub
'    Else
'
'    End If
    
    Exit Sub
hell_:
    msubPesanError
End Sub

Private Sub cboJnsKelaminPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTempatLahir.SetFocus
End Sub

Private Sub subLoadBayi()
    On Error GoTo hell_
    Set rs = Nothing
    strSQL = "SELECT  NamaIbuBayi, JKBayi, TglLahir, NoUrutBayiLahir,Tahun,Bulan,Hari,Alamat,RTRW,Telepon,Kelurahan,Kecamatan,Kota,Propinsi From [dbo].[V_DaftarNamaIbuBersalin] " & _
    " WHERE NamaIbuBayi LIKE '%" & txtNamaPasien.Text & "%'"
    Call msubRecFO(rs, strSQL)
    Set dgDaftarBayiRSUD.DataSource = rs
    With dgDaftarBayiRSUD
        .Columns("NamaIbuBayi").Width = 2000
        .Columns("JKBayi").Width = 600
        .Columns("JKBayi").Caption = "SEX"
        .Columns("TglLahir").Width = 1700
        .Columns("NoUrutBayiLahir").Width = 1300
        .Columns("Tahun").Width = 0
        .Columns("Bulan").Width = 0
        .Columns("Hari").Width = 0
        .Columns("Alamat").Width = 0
        .Columns("RTRW").Width = 0
        .Columns("Telepon").Width = 0
        .Columns("Kelurahan").Width = 0
        .Columns("Kecamatan").Width = 0
        .Columns("Kota").Width = 0
        .Columns("Propinsi").Width = 0
        .Top = 2880
        .Left = 1680
    End With
    Exit Sub
hell_:
    msubPesanError
End Sub

Private Sub cboNamaDepan_Change()

    If cboNamaDepan.Text = "Bayi" Then
'        cboJnsKelaminPasien.Enabled = True
'        cboJnsKelaminPasien.Text = "Perempuan"
'        chkCariNamaPasien.Enabled = False
'        If MsgBox("Ingin Mendaftarkan Bayi Yang Lahir di RSUD [VK Bersalin]???", vbYesNo, "Konfirmasi") = vbNo Then
'            chkCariBayi.Visible = False
'            chkCariBayi.value = vbUnchecked
'            If (txtNamaPasien.Enabled = True And txtNamaPasien.Visible = True) Then
'                txtNamaPasien.SetFocus
'            End If
'        Else
'            chkCariBayi.Visible = True
'          '  chkCariNamaPasien.Enabled = False
'            chkCariBayi.value = vbChecked
'            If (txtNamaPasien.Enabled = True And txtNamaPasien.Visible = True) Then
'                txtNamaPasien.SetFocus
'            End If
'        End If
        cboJnsKelaminPasien.Enabled = True
    ElseIf cboNamaDepan.Text = "Tn." Or cboNamaDepan.Text = "Sdr." Then
        cboJnsKelaminPasien.Text = "Laki-Laki"
        chkCariNamaPasien.Enabled = True
        chkCariBayi.Visible = False
        chkCariBayi.value = vbUnchecked
        lblNamaPasien.Caption = "Nama Lengkap"
        dgDaftarBayiRSUD.Visible = False
        cboJnsKelaminPasien.Enabled = False
    ElseIf cboNamaDepan.Text = "Ny." Or cboNamaDepan.Text = "Nn." Or cboNamaDepan = "Sdri" Then
        cboJnsKelaminPasien.Text = "Perempuan"
        chkCariNamaPasien.Enabled = True
        chkCariBayi.Visible = False
        chkCariBayi.value = vbUnchecked
        lblNamaPasien.Caption = "Nama Lengkap"
        dgDaftarBayiRSUD.Visible = False
        cboJnsKelaminPasien.Enabled = False
    Else
        cboJnsKelaminPasien.Enabled = True
        chkCariNamaPasien.Enabled = True
        chkCariBayi.Visible = False
        chkCariBayi.value = vbUnchecked
        lblNamaPasien.Caption = "Nama Lengkap"
        dgDaftarBayiRSUD.Visible = False
    End If
End Sub

Private Sub cboNamaDepan_Click()
    If txtFormPengirim = "frmDaftarPasienAsuransi" Then
        Call cboNamaDepan_Change
    Else
        If boltampil = True Then Call cboNamaDepan_Change
    End If
    
    If bolDetailPasien = True Then
        Call cboNamaDepan_Change
    End If
    
End Sub

Private Sub cboNamaDepan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtNamaPasien.SetFocus
        
        If cboNamaDepan.Text = "Bayi" Then
            cboJnsKelaminPasien.Enabled = True
            chkCariNamaPasien.Enabled = False
            If MsgBox("Ingin Mendaftarkan Bayi Yang Lahir di RSUD ???", vbYesNo, "Konfirmasi") = vbNo Then
                chkCariBayi.Visible = False
                chkCariBayi.value = vbUnchecked
                If (txtNamaPasien.Enabled = True And txtNamaPasien.Visible = True) Then
                    txtNamaPasien.SetFocus
                End If
            Else
                chkCariBayi.Visible = True
              '  chkCariNamaPasien.Enabled = False
                chkCariBayi.value = vbChecked
                If (txtNamaPasien.Enabled = True And txtNamaPasien.Visible = True) Then
                    txtNamaPasien.SetFocus
                End If
            End If
        End If
        
    End If
End Sub

Private Sub cboPegawaiToPasien_Change()
    If cboPegawaiToPasien.Text = "Pegawai RSUD" Then
        cboNamaDepan.SetFocus
    Else
        cboNamaDepan.SetFocus
    End If
End Sub

Private Sub cboPegawaiToPasien_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cboNamaDepan.SetFocus
End Sub

Private Sub cboPegawaiToPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboNamaDepan.SetFocus
End Sub

Private Sub chkCariBayi_Click()
    On Error Resume Next
    If chkCariBayi.value = vbChecked Then
        lblNamaPasien.Caption = "Nama Bayi"
        vTampil = True
    Else
        lblNamaPasien.Caption = "Nama Lengkap"
    End If
    txtNamaPasien.SetFocus
End Sub

Private Sub chkNoCM_Click()
Call msubRecFO(rs, "SELECT Value FROM dbo.SettingGlobal WHERE Prefix = 'IdHelpDesk' AND Value LIKE '%" & strIDPegawaiAktif & "%'")
If rs.EOF = True Then
    chkNoCM.value = 0
    MsgBox "Akses ditolak", vbCritical
    Exit Sub
Else
    If chkNoCM.value = Checked Then
        txtNoCM.Enabled = True
        txtNoCM.SetFocus
    Else
        txtNoCM.Text = ""
        txtNoCM.Enabled = False
        cboNamaDepan.SetFocus
    End If
End If
End Sub

Private Sub chkPegawaiToPasien_Click()
    If chkPegawaiToPasien.value = vbChecked Then
        cboPegawaiToPasien.Visible = True
        cboPegawaiToPasien.AddItem "Pegawai RSUD"
        cboPegawaiToPasien.AddItem "Keluarga Pegawai"
        vTampil = True
        cboPegawaiToPasien.SetFocus
    Else
        Call subClearData
        cboPegawaiToPasien.Visible = False
        dgPegawaiRSUD.Visible = False
        cboPegawaiToPasien.Clear
    End If
End Sub

Private Sub cmdDetailPasien_Click()
    On Error GoTo hell_
    Load frmDetailPasien
    
    strPropinsi = txtPropinsi.Text
    strKota = txtKota.Text
    strKelurahan = txtKelurahan.Text
    strKecamatan = txtKecamatan.Text
    strKodePos = txtKodePos.Text
    strRTRW = meRTRW.Text
    strAlamat = txtAlamat.Text
    
    With frmDetailPasien
        .Show
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = txtNamaPasien.Text
        .txtJK.Text = cboJnsKelaminPasien.Text
        .txtThn.Text = txtTahun.Text
        .txtBln.Text = txtBulan.Text
        .txtHr.Text = txtHari.Text
        '.txtFormPengirim.Text = Me.Name
    End With
    cmdSimpan.Enabled = True
    Exit Sub
hell_:
    msubPesanError
End Sub

Private Sub cmdRegMRS_Click()
    On Error GoTo hell_
    Dim TglAwalKlik As Date
    TglAwalKlik = Now
'    With frmRegistrasiAll
'        .Show
'        .txtKdAntrian = txtKdAntrian.Text
'        .txtnocm.Text = ""
'        .txtnocm.Text = txtnocm.Text
'        .txtNamaPasien.Text = txtNamaPasien.Text
'        .cboJK.Text = cboJnsKelaminPasien.Text
'        .txtThn.Text = txtTahun.Text
'        .txtBln.Text = txtBulan.Text
'        .txtHr.Text = txtHari.Text
'        If txtnocm.Text = "" Then .txtnocm.Text = mstrNoCM
'        If .dcInstalasi <> "" Then .dcSubInstalasi.SetFocus
'    End With
If txtFormPengirim.Text = Me.Name Then
    With frmRegistrasiRJPenunjang
        strSQL1 = "select * from V_AntrianPasienRegistrasi where kdantrian='" & txtKdAntrian.Text & "'"
        Call msubRecFO(rs1, strSQL1)
'                .dcRuangan.BoundText = rs1("KdRuangan").value
'                .dcRuangan.Text = rs1("NamaRuangan").value
                If cekHasilQueryKosong(rsL) = False Then
                    sendKdRuang = rsL("NamaRuangan")
                    .lblRuangan.Caption = "PILIH RUANGAN  = " + sendKdRuang
                    .fraPEmberitahuan.Visible = True
                
                    pengirim = Me.Caption
                
                End If
              
                
                .Show
                .txtKdAntrian = txtKdAntrian.Text
                .txtFormPengirim = txtFormPengirim.Text
                .txtNoCM.Text = ""
                .txtNoCM.Text = txtNoCM.Text
                .txtNamaPasien.Text = cboNamaDepan.Text + txtNamaPasien.Text
                .cboJK.Text = cboJnsKelaminPasien.Text
                .txtThn.Text = txtTahun.Text
                .txtBln.Text = txtBulan.Text
                .txtHr.Text = txtHari.Text
                If txtNoCM.Text = "" Then .txtNoCM.Text = mstrNoCM
'                If MstrKdRuanganAntrian <> "" Then
''                    .dcRuangan.Text = mstrNamaRuangan
''                    .dcRuangan.BoundText = MstrKdRuanganAntrian
'                      'allz 2018
'                    Call .dcRuangan_KeyPress(13)
'                    .dcRuangan.BoundText = MstrKdRuanganAntrian
'                    .dcRuangan.Text = mstrNamaRuangan
''                    .dcRuangan.BoundText = mstrKdRuanganPasien
'
'                    .fraPEmberitahuan.Visible = True
''                    strSQL1 = "select * from DataPegawai where idpegawai='" & mstrIdDokter & "'"
''                    Call msubRecFO(rs, strSQL1)
''                    If rs.EOF = False Then
''                        .dcDokter.BoundText = rs("IdPegawai").value
''                        .dcDokter.Text = rs("NamaLengkap").value
'
''                        .lblRuangan.Caption = "Daftarkan Pasien ke Ruangan: " & mstrNamaRuangan & " dan Pilih Dokter: " & rs("NamaLengkap").value
''                    Else
''                        .lblRuangan.Caption = "Daftarkan Pasien ke Ruangan: " & mstrNamaRuangan & " dan Pilih Dokter: -"
''                    End If
'                End If
            End With
    End If
    
    If SP_PERFORMA(Me.Name, cmdRegMRS.Caption, "NRM:" & txtNoCM.Text & " KDRU:" & mstrKdRuangan, strIDPegawaiAktif, Format(TglAwalKlik, "yyyy-MM-dd HH:mm:ss"), Format(Now, "yyyy-MM-dd HH:mm:ss"), "DONE", ws1.LocalHostName, ws1.LocalIP, "A") Then Exit Sub
'    Unload Me
'    Unload frmDetailPasien
    Exit Sub
hell_:
    msubPesanError
    Resume 0
End Sub

Private Function cekHasilQueryKosong(recordset As ADODB.recordset) As Boolean
    On Error GoTo duaDuaLima
        If recordset.RecordCount > 0 Then cekHasilQueryKosong = False
        
        Exit Function
duaDuaLima:
    cekHasilQueryKosong = True
End Function

Private Sub cmdSimpan_Click()
    
    On Error GoTo errLoad
    
    Dim TglAwalKlik As Date
    TglAwalKlik = Now
    If funcCekValidasi = False Then Exit Sub
    If txtTahun.Text = "" Then txtTahun.Text = 0
    If txtBulan.Text = "" Then txtBulan.Text = 0
    If txtHari.Text = "" Then txtHari.Text = 0
    If Len(Trim(txtTelepon.Text)) = 0 Then
        txtTelepon.SetFocus
        MsgBox "Silahkan lengkapi No. Telepon pasien", vbExclamation
        Exit Sub
    End If
    
    Call sp_IdentitasPasien(dbcmd)
    
    If ValNoCM = False Then Exit Sub
    
    Call sp_DetailPasien(dbcmd)
    
    'Diganti
'    If txtNamaPJ.Text = "" Then
'    Else
'        Call sp_PenanggungJawab(dbcmd)
'    End If
    
    'Jadi kieu
    If txtNamaPJ.Text <> "" Then
        Call sp_PenanggungJawab(dbcmd)
    End If
    
    If txtFormPengirim.Text = "frmDaftarReservasiPasien" Then
        dbConn.Execute "Update ReservasiPasien Set NoCM = '" & mstrNoCM & "' where Noreservasi ='" & txtNoReservasi.Text & "'"
    End If
    
    chkPegawaiToPasien.Enabled = False
    
    If chkPegawaiToPasien.value = vbChecked And cboPegawaiToPasien.Text = "Keluarga Pegawai" Then
        If SimpanConvertPegawaiToPasien = False Then Exit Sub
    End If
    
    If chkCariBayi.value = vbChecked Then
        If MappingbayiLahir() = False Then Exit Sub
    End If

    Call subEnableButtonReg(True)
    If strPasien = "Lama" Then
        If blnCariPasien = True Then
            Call frmCariPasienNew.cmdsearch_Click
            Me.ZOrder 0
        End If
    ElseIf strPasien = "LamaReg" Then
        frmDaftarPasienRJRIIGD.cmdCari_Click
        cmdTutup_Click
    Else
        If cmdRegMRS.Visible And cmdRegMRS.Enabled = True Then
            cmdRegMRS.SetFocus
        Else
            cmdTutup.SetFocus
        End If
    End If
    
'    Call Form_KeyDown(112, 0)
    If mstrKdAntrian <> "" Then
        strSQL = "update AntrianPasienRegistrasi set NoCm='" & txtNoCM.Text & "' where kdAntrian='" & mstrKdAntrian & "'"
        Call msubRecFO(rs, strSQL)
    End If
    
    'upload file
    If StrSelectedFileName <> Null Or StrSelectedFileName <> "" Then
'        Call msubRecFO(rsx, "delete DetailIdentitasPasien where nocm = '" & mstrNoCM & "'; " & _
'                            "insert into DetailIdentitasPasien values ('" & mstrNoCM & "', '" & StrSelectedFileName & "', '" & strIDPegawaiAktif & "', GETDATE())")
        Call UploadFileKeServer(StrSelectedFileLocation, StrSelectedFileName)
    End If
    
    If SP_PERFORMA(Me.Name, cmdSimpan.Name, "NRM:" & txtNoCM.Text & " KDRU:" & mstrKdRuangan, strIDPegawaiAktif, Format(TglAwalKlik, "yyyy-MM-dd HH:mm:ss"), Format(Now, "yyyy-MM-dd HH:mm:ss"), "DONE", ws1.LocalHostName, ws1.LocalIP, "A") Then Exit Sub
    Exit Sub
errLoad:
    Call msubPesanError
'Resume 0
End Sub

Private Function SP_PERFORMA(NamaFormf As String, NamaProsesf As String, Keteranganf As String, IdUserf As String, TglAwalKlikf As Date, TglSelesaiKlikf As Date, Statusf As String, NamaPCf As String, LocalIPf As String, STS As String) As Boolean
On Error GoTo ERRFix
SP_PERFORMA = True
Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NamaForm", adVarChar, adParamInput, 100, NamaFormf)
        .Parameters.Append .CreateParameter("NamaProses", adVarChar, adParamInput, 100, NamaProsesf)
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 500, Keteranganf)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, IdUserf)
        .Parameters.Append .CreateParameter("TglAwalKlik", adDate, adParamInput, , Format(TglAwalKlikf, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("TglSelesaiKlik", adDate, adParamInput, , Format(TglSelesaiKlikf, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("Status", adVarChar, adParamInput, 50, Statusf)
        .Parameters.Append .CreateParameter("NamaPC", adVarChar, adParamInput, 100, NamaPCf)
        .Parameters.Append .CreateParameter("LocalIP", adVarChar, adParamInput, 100, LocalIPf)
        .Parameters.Append .CreateParameter("STS", adVarChar, adParamInput, 1, STS)

        .ActiveConnection = dbConn
        .CommandText = "dbo.ADD_PERFORMAAPLIKASI"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam proses penyimpanan data performa aplikasi", vbCritical, "Validasi"
            SP_PERFORMA = False
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
Exit Function
ERRFix:
    Call msubPesanError
    SP_PERFORMA = False
End Function

Private Sub sp_DetailPasien(ByVal adoCommand As ADODB.Command)
Dim strRhesus As String
    If chkRhesus.value = 1 Then
        strRhesus = "+"
    Else
        strRhesus = "-"
    End If
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        If cboGD.Text <> "" Then
            .Parameters.Append .CreateParameter("GolDarah", adVarChar, adParamInput, 2, cboGD.Text)
        Else
            .Parameters.Append .CreateParameter("GolDarah", adVarChar, adParamInput, 2, Null)
        End If
        .Parameters.Append .CreateParameter("Rhesus", adChar, adParamInput, 1, strRhesus)
        If dcstsPernikahan.Text <> "" Then
            .Parameters.Append .CreateParameter("StatusNikah", adVarChar, adParamInput, 50, dcstsPernikahan.Text)
        Else
            .Parameters.Append .CreateParameter("StatusNikah", adVarChar, adParamInput, 50, Null)
        End If
        .Parameters.Append .CreateParameter("Pekerjaan", adVarChar, adParamInput, 50, Trim(Left(dcPekerjaan.Text, 30)))
        If dcAgama.Text <> "" Then
            .Parameters.Append .CreateParameter("Agama", adVarChar, adParamInput, 20, Trim(Left(dcAgama.Text, 20)))
        Else
            .Parameters.Append .CreateParameter("Agama", adVarChar, adParamInput, 20, Null)
        End If
        If dcSuku.Text <> "" Then
            .Parameters.Append .CreateParameter("Suku", adVarChar, adParamInput, 20, Trim(Left(dcSuku.Text, 20)))
        Else
            .Parameters.Append .CreateParameter("Suku", adVarChar, adParamInput, 20, Null)
        End If
        .Parameters.Append .CreateParameter("Pendidikan", adVarChar, adParamInput, 25, IIf(dcPendidikan.Text = "", Null, dcPendidikan.Text))
        .Parameters.Append .CreateParameter("Kewarganegaraan", adVarChar, adParamInput, 1, IIf(dcWarganegara.BoundText = "", Null, dcWarganegara.BoundText))
        .Parameters.Append .CreateParameter("Bahasa", adVarChar, adParamInput, 250, IIf(dcBahasa.Text = "", Null, dcBahasa.Text))
        .ActiveConnection = dbConn
        .CommandText = "dbo.AU_DetailPasienFromPasien"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data Detail Pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("AU_DetailPasienFromPasien")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Private Sub sp_PenanggungJawab(ByVal adoCommand As ADODB.Command)
Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("NamaPJ", adVarChar, adParamInput, 50, txtNamaPJ.Text)
        .Parameters.Append .CreateParameter("PekerjaanPJ", adVarChar, adParamInput, 30, dcPekerjaan.Text)
        
        .Parameters.Append .CreateParameter("Hubungan", adChar, adParamInput, 2, strkdHubungan)
        
        .Parameters.Append .CreateParameter("AlamatPJ", adVarChar, adParamInput, 70, txtAlamatPJ.Text)
        .Parameters.Append .CreateParameter("PropinsiPJ", adVarChar, adParamInput, 60, txtPropinsiPJ.Text)
        .Parameters.Append .CreateParameter("KotaPJ", adVarChar, adParamInput, 60, txtKotaPJ.Text)
        .Parameters.Append .CreateParameter("KecamatanPJ", adVarChar, adParamInput, 60, txtKecamatanPJ.Text)
        .Parameters.Append .CreateParameter("KelurahanPJ", adVarChar, adParamInput, 60, txtKelurahanPJ.Text)
        .Parameters.Append .CreateParameter("RTRWPJ", adVarChar, adParamInput, 10, meRTRWPJ.Text)
        .Parameters.Append .CreateParameter("KodeposPJ", adVarChar, adParamInput, 10, txtKodePosPJ.Text)
        .Parameters.Append .CreateParameter("TeleponPJ", adVarChar, adParamInput, 20, txtTeleponPJ.Text)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_PenanggungJawabPasien "
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data Detail Pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("AU_DetailPasien")
        End If
        
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Private Sub cmdTambah_Click()
    dgDaftarBayiRSUD.Visible = False
    chkCariBayi.value = vbUnchecked
    chkCariBayi.Visible = False
    Call subClearData
    Call subEnableButtonReg(False)
'    Unload Me
'    frmPasienBaru.Show
End Sub

Private Sub cmdTutup_Click()
    If cmdSimpan.Enabled = True Then
        If MsgBox("Simpan data pasien baru ", vbQuestion + vbYesNo, "Konfirmasi") = vbYes Then
            Call cmdSimpan_Click
            Exit Sub
        End If
    End If
    strTutup = True
    If bolstrpasien = False Then
        strPasien = "View"
    End If
    bolDetailPasien = False
    'If OpenBy = "RESERVASI" Then frmDaftarReservasiPasien.Show '//yayang.agus =refresh grid reservasi
    OpenBy = ""
    Unload Me
End Sub

Private Sub dgDaftarBayiRSUD_DblClick()
    Call dgDaftarBayiRSUD_KeyPress(13)
    dgDaftarBayiRSUD.Visible = False
End Sub

Private Sub dgDaftarBayiRSUD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        vTampil = False
        
        With dgDaftarBayiRSUD
        If (.Row <> -1) Then
            'txtTahun.Text = .Columns("Tahun")
            'txtBulan.Text = .Columns("Bulan")
            'txtHari.Text = .Columns("Hari")
            'sNoUrutBayiLahir = .Columns("NoUrutBayiLahir")
            meTglLahir.Text = Format(Now, "dd/mm/yyyy")
            Call meTglLahir_KeyPress(13)
            txtNoCMIbu.Text = .Columns("NoCM")
            txtAlamat.Text = .Columns("Alamat")
            If .Columns("RTRW") = "" Then
                meRTRW.Text = "00/00"
            Else
                meRTRW.Text = .Columns("RTRW")
            End If
            txtKecamatan = .Columns("Kecamatan")
            txtKelurahan = .Columns("Kelurahan")
            txtTelepon = .Columns("Telepon")
            txtKota = .Columns("Kota")
            txtPropinsi = .Columns("Propinsi")
            Call dcstsPernikahan_GotFocus
            dcstsPernikahan.Text = "Belum Menikah"
            dcAgama.Text = .Columns("Agama")
            dcSuku.Text = .Columns("Suku")
            txtNamaPasien.Text = "BY." & .Columns("NamaIbuBayi")
            txtNamaPasien.Text = StrConv(txtNamaPasien.Text, vbUpperCase)
'            If .Columns("SEX").value = "L" Then
'                cboJnsKelaminPasien.Text = "Laki-Laki"
'            Else
'                cboJnsKelaminPasien.Text = "Perempuan"
'            End If
            dgDaftarBayiRSUD.Visible = False
        Else
            MsgBox "Data Bayi tidak ditemukan"
            txtNamaPasien.Text = ""
        End If
        End With
        dgDaftarBayiRSUD.Visible = False
        txtNoIdentitas.SetFocus
        vTampil = True
        dgDaftarBayiRSUD.Visible = False
    
    End If
End Sub

Private Sub dgKeluargaPegawai_DblClick()
If dgKeluargaPegawai.ApproxCount = 0 Then Exit Sub
    Call dgKeluargaPegawai_KeyPress(13)
End Sub

Private Sub dgKeluargaPegawai_KeyPress(KeyAscii As Integer)
On Error GoTo hell
    If KeyAscii = 13 Then
        vTampil = False
        vcektanggaLahir = True
        With dgKeluargaPegawai
            txtNamaPasien.Text = .Columns("NamaKeluarga")
            meTglLahir.Text = .Columns("TglLahir")
            sNoUrut = .Columns("NoUrut")
            sIdPegawai = .Columns("IdPegawai")
            sKdHubungan = .Columns("KdHubungan")
            If .Columns(1).value = "L" Then
                cboJnsKelaminPasien.Text = "Laki-Laki"
            Else
                cboJnsKelaminPasien.Text = "Perempuan"
            End If
        End With
        dgKeluargaPegawai.Visible = False
        txtNoIdentitas.SetFocus
'        meTglLahir_Change
        vcektanggaLahir = False
        vTampil = True
    End If
Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub dgPegawaiRSUD_DblClick()
    Call dgPegawaiRSUD_KeyPress(13)
    Call meTglLahir_LostFocus
End Sub

Private Sub dgPegawaiRSUD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    vTampil = False
    vcektanggaLahir = True
        With dgPegawaiRSUD
            txtNamaPasien.Text = .Columns("NamaLengkap")
            txtTempatLahir.Text = .Columns("TempatLahir")
            If .Columns("TglLahir") = "" Then
                meTglLahir.Text = "__/__/____"
            Else
                meTglLahir.Text = .Columns("TglLahir")
            End If
            If .Columns(1).value = "L" Then
                cboJnsKelaminPasien.Text = "Laki-Laki"
            Else
                cboJnsKelaminPasien.Text = "Perempuan"
            End If
            
            If .Columns("KdTitle") = "01" Then
               
            ElseIf .Columns("KdTitle") = "02" Then
                cboNamaDepan.Text = "Nn."
                cboNamaDepan.Enabled = False
            ElseIf .Columns("KdTitle") = "03" Then
                cboNamaDepan.Text = "Ny."
                cboNamaDepan.Enabled = False
            ElseIf .Columns("KdTitle") = "04" Then
                cboNamaDepan.Text = "Tn."
                cboNamaDepan.Enabled = False
            End If
            
            If .Columns("KdTitle") = "" Then
               If .Columns(1).value = "L" Then
                   cboNamaDepan.Text = "Tn."
                   cboNamaDepan.Enabled = False
               Else
                   cboNamaDepan.Text = "Tn."
                   cboNamaDepan.Enabled = False
               End If
            End If
                              
        End With
        dgPegawaiRSUD.Visible = False
        txtNoIdentitas.SetFocus
'        Call meTglLahir_LostFocus
    vcektanggaLahir = False
    vTampil = True
    End If
End Sub

Private Sub dtpTglPendaftaran_Change()
    dtpTglPendaftaran.MaxDate = Now
End Sub

Private Sub dtpTglPendaftaran_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cboNamaDepan.SetFocus
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim subCtrlKey As String
    On Error Resume Next
    subCtrlKey = (Shift + vbCtrlMask)
    Select Case KeyCode
        Case vbKeyF1
            If txtNoCM.Text = "" Then
                MsgBox "Data pasien harus dilengkapi", vbInformation
            Else
                mstrNoCM = txtNoCM.Text
                Call subPrintRegistrasiBarcode
            End If
        Case vbKeyF7
            If txtNoCM.Text = "" Then
                MsgBox "Data pasien harus dilengkapi", vbInformation
            Else
                Call subPrintLabelDaftar
            End If
        Case vbKeyL
            If subCtrlKey = 4 Then
                Unload Me
'                frmRegistrasiAll.Show
                'Call MDIUtama.mnupl_Click
            End If
        Case vbKeyF3
            Unload Me
            frmCariPasienNew.Show
        Case 27
            dgKeluargaPegawai.Visible = False
            dgPegawaiRSUD.Visible = False
            dgDaftarBayiRSUD.Visible = False
    End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub Form_Load()
'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    dtpTglPendaftaran.MaxDate = Now
    dtpTglPendaftaran.value = Now
    j = 0
        
    strBanyakNoCM = 0
    strSQL = "Select value from SettingGlobal where Prefix = 'LenNoCM'"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
        strBanyakNoCM = rs(0).value
'    Else
'        strBanyakNoCM = "6"
    End If
    
    txtNoCM.MaxLength = strBanyakNoCM
        
'    subDcSource "Propinsi"
    If strPasien = "Lama" Then
        Call subEnableButtonReg(True)
        Call subVisibleButtonReg(True)
        cmdSimpan.Enabled = True
    ElseIf strPasien = "View" Then
        Call subEnableButtonReg(True)
        Call subVisibleButtonReg(False)
        cmdSimpan.Enabled = True
        cmdRegMRS.Visible = False
    ElseIf strPasien = "LamaReg" Then
        Call subEnableButtonReg(True)
        Call subVisibleButtonReg(False)
        cmdSimpan.Visible = True
        cmdSimpan.Enabled = True
        cmdRegMRS.Visible = False
    ElseIf strPasien = "Reservasi" Then
        Call subEnableButtonReg(True)
        Call subVisibleButtonReg(True)
        cmdSimpan.Enabled = True
        cmdRegMRS.Visible = False
    ElseIf strPasien = "Asuransi" Then
        Call subEnableButtonReg(True)
        Call subVisibleButtonReg(True)
        cmdSimpan.Enabled = True
        cmdRegMRS.Visible = False

    ElseIf strPasien = "LamaReg" Then


    End If

    If LCase(strPasien) = "baru" Then
        Call cmdTambah_Click
    ElseIf strPasien = "Reservasi" Then
        Call cmdTambah_Click
    ElseIf strPasien = "Rujukan" Then
        Call cmdTambah_Click
    Else
        Call subLoadDataPasien(mstrNoCM)
    End If
    framecarinamapasien.Visible = False
    '2+2=5
    Timer2.Enabled = True
    
    Call msubDcSource(dcAgama, rs, "SELECT Agama as kdAgama,Agama FROM Agama where StatusEnabled='1' Order By Agama")
    
    ' untuk pengaturan agar saat cursor diarahkan menjadi icon tangan oleh RZ : 24/09/2019
    Hand.cursor = LoadCursor(0, IDC_Hand)
    ' ---------------------------------- END ----------------------------------
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If strTutup = True Then strTutup = False Else Call cmdTutup_Click
    If strPasien = "View" Then
'        If strRegistrasi = "RJ" Then
'        ElseIf strRegistrasi = "DaftarPasienRIRJIGD" Then
'            Call frmDaftarPasienRJRIIGD.cmdCari_Click
'        ElseIf strRegistrasi = "PasienLama" Then
'            Call frmRegistrasiAll.CariData
'        End If
    End If
'    If bolStatusFrmAntrian = True Then
'        frmDaftarAntrianRegistrasi_NEW.cmdCari_Click: bolStatusFrmAntrian = False
'        frmDaftarAntrianRegistrasi_NEW.Enabled = True
'    End If
    StrSelectedFileLocation = ""
    StrSelectedFileName = ""
End Sub

Private Sub meRTRW_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then txtTelepon.SetFocus
    If KeyAscii = 13 Then txtNoRumah.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub meRTRW_LostFocus()
    If meRTRW.Text <> "__/__" Then
        If InStr(1, meRTRW.Text, "_") <> 0 Then
            MsgBox "Format RT/RW adalah 00/00, harap isi RT/RW dengan benar", vbCritical, "Validasi"
            meRTRW.Mask = "##/##"
            meRTRW.SetFocus
            Exit Sub
        End If
    ElseIf meRTRW.Text = "__/__" Then
        meRTRW.Text = "00/00"
        Exit Sub
    End If
End Sub
Private Sub meTglLahir_KeyPress(KeyAscii As Integer)
    On Error GoTo errTglLahir
    If KeyAscii = 13 Then
'         HitungTanggalFromDatePicker = True
        If meTglLahir.Text = "__/__/____" Then
            txtTahun.SetFocus
            Exit Sub
        End If
        If funcCekValidasiTgl("TglLahir", meTglLahir) = "NoErr" Then
            Call subYearOldCount(Format(meTglLahir.Text, "yyyy/mm/dd"))
            txtTahun.Text = YOC_intYear
            txtBulan.Text = YOC_intMonth
            txtHari.Text = YOC_intDay
            
            If strPasien = "Lama" Or strPasien = "View" Or strPasien = "LamaReg" Then Exit Sub
            'txtNamaPanggilan.SetFocus
            txtAlamat.SetFocus
'            If (CCur(txtTahun.Text) = 0 And CCur(txtBulan.Text) = 0 And CCur(txtHari.Text) <= 28) Then
'                cboNamaDepan.Text = "Bayi"
'            ElseIf (CCur(txtTahun.Text) < 14 And CCur(txtBulan.Text) <= 12 And CCur(txtHari.Text) <= 31) Or (CCur(txtTahun.Text) = 14 And CCur(txtBulan.Text) = 0 And CCur(txtHari.Text) <= 2) Then
'                cboNamaDepan.Text = "An."
'            End If
        Else
            txtTahun.Text = ""
            txtBulan.Text = ""
            txtHari.Text = ""
        End If
        
'        If chkCariNamaPasien.value = vbChecked Then
'        strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu " & _
'                 "FROM         Pasien INNER JOIN " & _
'                 "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where NamaLengkap Like '%" & txtNamaPasien.Text & "%' and (NoIdentitas = '%" & txtNoIdentitas.Text & "%' or TglLahir = '" & Format(meTglLahir, "yyyy/MM/dd") & "') "
'                 Set rs = Nothing
'                 rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
'           ' Call msubRecFO(rs, strSQL)
'            Set dgCariNamaPasien.DataSource = rs
'            With dgCariNamaPasien
'                .Columns(0).Width = 1000
'                .Columns(0).Caption = "NoCM"
'                .Columns(1).Width = 2500
'                .Columns(1).Caption = "Nama Lengkap"
'                .Columns(2).Width = 500
'                .Columns(2).Caption = "JK"
'                .Columns(3).Width = 1200
'                .Columns(3).Caption = "Tgl Lahir"
'                .Columns(4).Width = 2500
'                .Columns(4).Caption = "Nama Ibu"
'            End With
'        End If
        
        Call CariPasien
        
    End If
    
    
    
    Call SetKeyPressToNumber(KeyAscii)
    Exit Sub
errTglLahir:
    If Err.Number = 5 Then Exit Sub
    MsgBox "Sudahkah anda mengganti Regional Setting komputer anda menjadi 'Indonesia'?" _
    & vbNewLine & "Bila sudah hubungi Administrator dan laporkan pesan kesalahan berikut:" _
    & vbNewLine & Err.Number & " - " & Err.Description, vbCritical, "Validasi"
End Sub

Private Sub meTglLahir_LostFocus()
    On Error GoTo errTglLahir
    If meTglLahir.Text = "__/__/____" Then Exit Sub
    If funcCekValidasiTgl("TglLahir", meTglLahir) = "NoErr" Then
        Call subYearOldCount(Format(meTglLahir.Text, "yyyy/mm/dd"))
        txtTahun.Text = YOC_intYear
        txtBulan.Text = YOC_intMonth
        txtHari.Text = YOC_intDay


    Else
        txtTahun.Text = ""
        txtBulan.Text = ""
        txtHari.Text = ""
    End If
    
    If chkCariNamaPasien.value = vbUnchecked Then Exit Sub
    
    strSQL = "Select * from Pasien where title = '" & cboNamaDepan.Text & "' and namaLengkap like '%" & Left(txtNamaPasien.Text, 5) & "%' and (TempatLahir = '" & txtTempatLahir.Text & "' and tglLahir = '" & Format(meTglLahir.Text, "yyyy/mm/dd") & "')"
    Call msubRecFO(rs2, strSQL)
    If rs2.EOF = False Then
        With frDataPasien
            .Visible = True
            .Left = 120
            .Top = 1080
        End With
        Set dgDataPasien.DataSource = rs2
    End If
    
    Exit Sub
errTglLahir:
    MsgBox "Sudahkah anda mengganti Regional Setting komputer anda menjadi 'Indonesia'?" _
    & vbNewLine & "Bila sudah hubungi Administrator dan laporkan pesan kesalahan berikut:" _
    & vbNewLine & Err.Number & " - " & Err.Description, vbCritical, "Validasi"
End Sub

Private Sub txtAlamat_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
            
        If chkCariNamaPasien.value = 1 Then
            Call CariPasien
        Else
            meRTRW.SetFocus
        End If
    
    End If
    
End Sub

Private Sub txtAlamat_LostFocus()
    txtAlamat = StrConv(txtAlamat, vbUpperCase)
End Sub

Private Sub txtBulan_Change()
    Dim dTglLahir As Date
'    If (HitungTanggalFromDatePicker = True) Then Exit Sub
    If txtBulan.Text = "" And txtTahun.Text = "" Then txtHari.SetFocus: Exit Sub
    If txtBulan.Text = "" Then txtBulan.Text = 0
    If txtTahun.Text = "" And txtHari.Text = "" Then
        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), Date)
    ElseIf txtTahun.Text <> "" And txtHari.Text <> "" Then
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), dTglLahir)

'        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
'        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
'        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
    ElseIf txtTahun.Text = "" And txtHari.Text <> "" Then
        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
    ElseIf txtTahun.Text <> "" And txtHari.Text = "" Then
        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), Date)
        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
    End If
        meTglLahir.Text = dTglLahir
    
End Sub

Private Sub txtBulan_KeyPress(KeyAscii As Integer)
    Dim dTglLahir As Date
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        If txtBulan.Text = "" And txtTahun.Text = "" Then txtHari.SetFocus: Exit Sub
        If txtBulan.Text = "" Then txtBulan.Text = 0
        If txtTahun.Text = "" And txtHari.Text = "" Then
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), Date)
        ElseIf txtTahun.Text <> "" And txtHari.Text <> "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        ElseIf txtTahun.Text = "" And txtHari.Text <> "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
        ElseIf txtTahun.Text <> "" And txtHari.Text = "" Then
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), Date)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        End If
        meTglLahir.Text = dTglLahir
        txtHari.SetFocus
    End If
End Sub

Private Sub txtHari_Change()
    Dim dTglLahir As Date
    Dim t As Date
'    If (HitungTanggalFromDatePicker = True) Then Exit Sub
     If txtHari.Text = "" And txtBulan.Text = "" And txtTahun.Text = "" Then txtAlamat.SetFocus: Exit Sub
    If txtHari.Text = "" Then txtHari.Text = 0
    If txtTahun.Text = "" And txtBulan.Text = "" Then
        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
    ElseIf txtTahun.Text <> "" And txtBulan.Text <> "" Then
        Call msubRecFO(rsz, "Select value From SettingGlobal where prefix ='FormatTanggalLahir'")
        If rsz("Value").value = 1 Then
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), dTglLahir)
        Else
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        End If
    ElseIf txtTahun.Text = "" And txtBulan.Text <> "" Then
        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)

    ElseIf txtTahun.Text <> "" And txtBulan.Text = "" Then
        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
    End If
        meTglLahir.Text = dTglLahir
End Sub

Private Sub txtHari_KeyPress(KeyAscii As Integer)
    Dim dTglLahir As Date
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        If txtHari.Text = "" And txtBulan.Text = "" And txtTahun.Text = "" Then txtAlamat.SetFocus: Exit Sub
        If txtHari.Text = "" Then txtHari.Text = 0
        If txtTahun.Text = "" And txtBulan.Text = "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
        ElseIf txtTahun.Text <> "" And txtBulan.Text <> "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        ElseIf txtTahun.Text = "" And txtBulan.Text <> "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
        ElseIf txtTahun.Text <> "" And txtBulan.Text = "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        End If
        meTglLahir.Text = dTglLahir
      '  txtNamaPanggilan.SetFocus
       txtAlamat.SetFocus
    End If
End Sub

Private Sub txtKota_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyUp
            If dgAlamat.Visible = True Then dgAlamat.SetFocus
        Case vbKeyDown
            If dgAlamat.Visible = True Then dgAlamat.SetFocus
    End Select
End Sub

Private Sub txtKota_KeyPress(KeyAscii As Integer)
    Dim DalamKota As String
    
'    If KeyAscii = 13 Then
        dgAlamat.Visible = True
        strCrAlamat = "KOTA"
        txtKelurahan.Text = ""
        txtKecamatan.Text = ""
        txtPropinsi.Text = ""
'    End If
    
    strSQL11 = "Select Value From SettingGlobal Where Prefix = 'CheckDalamKota'"
    Call msubRecFO(rs1, strSQL11)
    DalamKota = rs1(0).value
    
    If chkLuarKota.value = Checked Then
        strSQL = "select DISTINCT TOP 20 NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKotaKabupaten like '%" & txtKota.Text & "%' and StatusEnabled = '1' and NamaKotaKabupaten is not null order by NamaKotaKabupaten asc"
    Else
        strSQL = "select DISTINCT NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKotaKabupaten like '%" & txtKota.Text & "%' and StatusEnabled = '1' and NamaKotaKabupaten is not null and kdKotaKabupaten = '" & DalamKota & "' order by NamaKotaKabupaten asc"
    End If
    
    Call msubRecFO(rsKota, strSQL)
    Set dgAlamat.DataSource = rsKota
    With dgAlamat
        .Columns(0).Width = 2000
        .Columns(1).Width = 2600
        .Columns(2).Width = 2500
        .Top = (fraAlamatPas.Top + txtKota.Top) - dgAlamat.Height
        .Left = fraAlamatPas.Left + txtKota.Left
    End With
    
    If KeyAscii = 13 Or KeyAscii = 9 Then
        If dgAlamat.Visible = True Then
            dgAlamat.SetFocus
        End If
    End If
    
    If KeyAscii = 27 Then dgAlamat.Visible = False
End Sub

Private Sub txtKecamatan_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyUp
            If dgAlamat.Visible = True Then dgAlamat.SetFocus
        Case vbKeyDown
            If dgAlamat.Visible = True Then dgAlamat.SetFocus
    End Select
End Sub

Private Sub txtKecamatan_KeyPress(KeyAscii As Integer)
    Dim DalamKota As String
    
'    If KeyAscii = 13 Then
        dgAlamat.Visible = True
        strCrAlamat = "KEC"
        txtKelurahan.Text = ""
        txtKota.Text = ""
        txtPropinsi.Text = ""
'    End If
    
    strSQL11 = "Select Value From SettingGlobal Where Prefix = 'CheckDalamKota'"
    Call msubRecFO(rs1, strSQL11)
    DalamKota = rs1(0).value
    
    If chkLuarKota.value = Checked Then
        strSQL = "select DISTINCT TOP 20 NamaKecamatan, NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKecamatan like '%" & txtKecamatan.Text & "%' and StatusEnabled = '1' and NamaKecamatan is not null order by NamaKecamatan asc"
    Else
        strSQL = "select DISTINCT NamaKecamatan, NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKecamatan like '%" & txtKecamatan.Text & "%' and StatusEnabled = '1' and NamaKecamatan is not null and kdKotaKabupaten = '" & DalamKota & "' order by NamaKecamatan asc"
    End If
    
    Call msubRecFO(rsKecamatan, strSQL)
    Set dgAlamat.DataSource = rsKecamatan
    With dgAlamat
        .Columns(0).Width = 2000
        .Columns(1).Width = 2600
        .Columns(2).Width = 2500
        .Columns(3).Width = 2500
        .Top = (fraAlamatPas.Top + txtKecamatan.Top) - dgAlamat.Height
        .Left = fraAlamatPas.Left + txtKecamatan.Left
    End With
    
    If KeyAscii = 13 Or KeyAscii = 9 Then
        If dgAlamat.Visible = True Then
            dgAlamat.SetFocus
        End If
    End If
    
    If KeyAscii = 27 Then dgAlamat.Visible = False
End Sub

Private Sub txtKelurahan_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyUp
            If dgAlamat.Visible = True Then dgAlamat.SetFocus
        Case vbKeyDown
            If dgAlamat.Visible = True Then dgAlamat.SetFocus
    End Select
End Sub

Private Sub txtKelurahan_KeyPress(KeyAscii As Integer)
    Dim DalamKota As String
    
'    If KeyAscii = 13 Then
        dgAlamat.Visible = True
        strCrAlamat = "KEL"
        txtKecamatan.Text = ""
        txtKota.Text = ""
        txtPropinsi.Text = ""
'    End If
    
    strSQL11 = "Select Value From SettingGlobal Where Prefix = 'CheckDalamKota'"
    Call msubRecFO(rs1, strSQL11)
    DalamKota = rs1(0).value
    
    If chkLuarKota.value = Checked Then
        strSQL = "select DISTINCT TOP 20 NamaKelurahan, NamaKecamatan, NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKelurahan like '%" & txtKelurahan.Text & "%' and StatusEnabled = '1' and NamaKelurahan is not null order by NamaKelurahan asc"
    Else
        strSQL = "select DISTINCT NamaKelurahan, NamaKecamatan, NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKelurahan like '%" & txtKelurahan.Text & "%' and StatusEnabled = '1' and NamaKelurahan is not null and kdKotaKabupaten = '" & DalamKota & "' order by NamaKelurahan asc"
    End If
    
    Call msubRecFO(rsKelurahan, strSQL)
    Set dgAlamat.DataSource = rsKelurahan
    With dgAlamat
        .Columns(0).Width = 2000
        .Columns(1).Width = 2600
        .Columns(2).Width = 2500
        .Columns(3).Width = 2500
'        .Top = 3960
'        .Left = 240
        .Top = (fraAlamatPas.Top + txtKelurahan.Top) - dgAlamat.Height
        .Left = fraAlamatPas.Left + txtKelurahan.Left
    End With
    
    If KeyAscii = 13 Or KeyAscii = 9 Then
        If dgAlamat.Visible = True Then
            dgAlamat.SetFocus
        End If
    End If
    
    If KeyAscii = 27 Then dgAlamat.Visible = False
End Sub

Private Sub txtKelurahanPJ_KeyPress(KeyAscii As Integer)
Dim DalamKota As String
    dgAlamatPJ.Visible = True
    
    strSQL11 = "Select Value From SettingGlobal Where Prefix = 'CheckDalamKota'"
    Call msubRecFO(rs1, strSQL11)
    DalamKota = rs1(0).value
    
    If chkLuarKota.value = Checked Then
        strSQL = "select NamaKelurahan, NamaKecamatan, NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKelurahan like '%" & txtKelurahanPJ.Text & "%' and StatusEnabled = '1' and NamaKelurahan is not null order by NamaKelurahan asc"
    Else
        strSQL = "select NamaKelurahan, NamaKecamatan, NamaKotaKabupaten, NamaPropinsi, KodePos from V_Wilayah where NamaKelurahan like '%" & txtKelurahanPJ.Text & "%' and StatusEnabled = '1' and NamaKelurahan is not null and kdKotaKabupaten = '" & DalamKota & "' order by NamaKelurahan asc"
    End If
    
    Call msubRecFO(rsKelurahan, strSQL)
    Set dgAlamatPJ.DataSource = rsKelurahan
    With dgAlamatPJ
        .Columns(0).Width = 2000
        .Columns(1).Width = 2600
        .Columns(2).Width = 2500
        .Columns(3).Width = 2500
        .Top = 3120
        .Left = 9120
    End With
    
    If KeyAscii = 13 Or KeyAscii = 9 Then
        If dgAlamatPJ.Visible = True Then
            dgAlamatPJ.SetFocus
        End If
    End If
    
    If KeyAscii = 27 Then dgAlamatPJ.Visible = False
End Sub

Private Sub txtKodePos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cboGD.SetFocus
    End If
End Sub

Private Sub txtKodePosPJ_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        If cmdSimpan.Enabled = False Then Exit Sub
        cmdSimpan.SetFocus
    End If
End Sub

Private Sub txtNamaPasien_Change()
If chkCariNamaPasien.value = 1 Then
    txtNamaPasien.SetFocus
    vTampil = True
    If Len(txtNamaPasien.Text) >= 2 Then
        Call CariPasien
    End If
    If dgCariNamaPasien.ApproxCount = 0 Or Len(txtNamaPasien.Text) = 0 Then
        framecarinamapasien.Visible = False
    Else
        framecarinamapasien.Visible = True
    End If
ElseIf chkCariBayi.value = 1 Then
    txtNamaPasien.SetFocus
    vTampil = True
    If Len(txtNamaPasien.Text) >= 0 Then
        Call CariPasien
    End If
        dgDaftarBayiRSUD.Visible = True
Else
    framecarinamapasien.Visible = False
    vTampil = False
End If

'    On Error Resume Next
'    If vTampil = False Then Exit Sub
'    If chkPegawaiToPasien.value = vbChecked And cboPegawaiToPasien.Text = "Pegawai RSUD" Then
'        dgPegawaiRSUD.Visible = True
'        strSQL = "SELECT NamaLengkap, JenisKelamin, TempatLahir, TglLahir,KdTitle FROM DataPegawai WHERE NamaLengkap like'" & txtNamaPasien.Text & "%'ORDER BY NamaLengkap"
'        Call msubRecFO(rs, strSQL)
'        Set dgPegawaiRSUD.DataSource = rs
'        With dgPegawaiRSUD
'            .Columns(0).Width = 3300
'            .Columns(1).Width = 0
'            .Columns(2).Width = 0
'            .Columns(3).Width = 0
'            .Columns(4).Width = 0
'            .Top = 3480
'            .Left = 1680
'        End With
'    End If
'    If chkPegawaiToPasien.value = vbChecked And cboPegawaiToPasien.Text = "Keluarga Pegawai" Then
'        dgKeluargaPegawai.Visible = True
'        strSQL = "SELECT NamaKeluarga, JenisKelamin, TglLahir, NamaHubungan, NamaPegawai, NoUrut,IdPegawai,KdHubungan FROM    V_KeluargaPegawai" & _
'        " WHERE NamaKeluarga like'" & txtNamaPasien.Text & "%'ORDER BY NamaKeluarga"
'        Call msubRecFO(rs, strSQL)
'        Set dgKeluargaPegawai.DataSource = rs
'        With dgKeluargaPegawai
'            .Columns(0).Width = 2500
'            .Columns(1).Width = 400
'            .Columns(1).Caption = "JK"
'            .Columns(2).Width = 1200
'            .Columns(3).Width = 1200
'            .Columns(3).Caption = "Hubungan"
'            .Columns(4).Width = 2000
'            .Columns(5).Width = 600
'            .Columns(6).Width = 0
'            .Columns(7).Width = 0
'            .Top = 3480
'            .Left = 1680
'        End With
'    End If
'    If chkCariBayi.value = vbChecked Then
'        dgDaftarBayiRSUD.Visible = True
'        Set rs = Nothing
'        strSQL = "SELECT  NamaIbuBayi, JKBayi, TglLahir, NoUrutBayiLahir,Tahun,Bulan,Hari From [dbo].[V_DaftarNamaIbuBersalin] " & _
'        " WHERE NamaIbuBayi LIKE '%" & txtNamaPasien.Text & "%'"
'        Call msubRecFO(rs, strSQL)
'        Set dgDaftarBayiRSUD.DataSource = rs
'        With dgDaftarBayiRSUD
'            .Columns("NamaIbuBayi").Width = 2000
'            .Columns("JKBayi").Width = 600
'            .Columns("JKBayi").Caption = "SEX"
'            .Columns("TglLahir").Width = 1700
'            .Columns("NoUrutBayiLahir").Width = 1300
'            .Columns("Tahun").Width = 0
'            .Columns("Bulan").Width = 0
'            .Columns("Hari").Width = 0
'            .Top = 3720
'            .Left = 1680
'        End With
''        Call subLoadBayi
'    End If
'
'    If chkCariNamaPasien.value = vbChecked Then
'        If meTglLahir.Text = "__/__/____" Then
'            strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu " & _
'                     "FROM         Pasien INNER JOIN " & _
'                     "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where NamaLengkap Like '%" & txtNamaPasien.Text & "%' or NoIdentitas = '%" & txtNoIdentitas.Text & "%' "
'                     Set rs = Nothing
'                     rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
'               ' Call msubRecFO(rs, strSQL)
'                Set dgCariNamaPasien.DataSource = rs
'                With dgCariNamaPasien
'                    .Columns(0).Width = 1000
'                    .Columns(0).Caption = "NoCM"
'                    .Columns(1).Width = 2500
'                    .Columns(1).Caption = "Nama Lengkap"
'                    .Columns(2).Width = 500
'                    .Columns(2).Caption = "JK"
'                    .Columns(3).Width = 1200
'                    .Columns(3).Caption = "Tgl Lahir"
'                    .Columns(4).Width = 2500
'                    .Columns(4).Caption = "Nama Ibu"
'                End With
'        Else
'            strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu " & _
'                     "FROM         Pasien INNER JOIN " & _
'                     "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where NamaLengkap Like '%" & txtNamaPasien.Text & "%' or NoIdentitas = '%" & txtNoIdentitas.Text & "%' or TglLahir = '" & Format(meTglLahir, "yyyy/MM/dd") & "' "
'                     Set rs = Nothing
'                     rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
'               ' Call msubRecFO(rs, strSQL)
'                Set dgCariNamaPasien.DataSource = rs
'                With dgCariNamaPasien
'                    .Columns(0).Width = 1000
'                    .Columns(0).Caption = "NoCM"
'                    .Columns(1).Width = 2500
'                    .Columns(1).Caption = "Nama Lengkap"
'                    .Columns(2).Width = 500
'                    .Columns(2).Caption = "JK"
'                    .Columns(3).Width = 1200
'                    .Columns(3).Caption = "Tgl Lahir"
'                    .Columns(4).Width = 2500
'                    .Columns(4).Caption = "Nama Ibu"
'                End With
'        End If
'    End If
'
End Sub

Private Sub txtNamaPasien_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then
        If dgPegawaiRSUD.Visible = True Then
            dgPegawaiRSUD.SetFocus
        ElseIf framecarinamapasien.Visible = True Then
            dgCariNamaPasien.SetFocus
        End If
    End If
End Sub

Private Sub txtNamaPasien_KeyPress(KeyAscii As Integer)
Dim boolChecked As Boolean

    If KeyAscii = 13 Then
        
        If chkCariBayi.value = 1 Then
            boolChecked = True
            GoTo lanjut
        End If
        
        If chkCariNamaPasien.value = 1 Then
            boolChecked = True
            GoTo lanjut
        End If
        
        If chkPegawaiToPasien.value = 1 Then
            boolChecked = True
            GoTo lanjut
        End If
        
lanjut:
        If boolChecked = False Then
            txtNoIdentitas.SetFocus
        Else
            Call CariPasien
            If chkCariNamaPasien.value = 1 Then
                dgCariNamaPasien.SetFocus
            ElseIf chkCariBayi.value = 1 Then
                dgDaftarBayiRSUD.SetFocus
            End If
            
        End If
        
    End If
    
    If KeyAscii = 27 Then dgPegawaiRSUD.Visible = False: dgKeluargaPegawai.Visible = False: dgDaftarBayiRSUD.Visible = False: dgCariNamaPasien.Visible = False
    Call SetKeyPressToChar(KeyAscii)
End Sub

Private Sub CariPasien()
    On Error Resume Next
    
'    If txtNamaPasien.Text = "" Then Exit Sub
    If vTampil = False Then Exit Sub
    If chkPegawaiToPasien.value = vbChecked And cboPegawaiToPasien.Text = "Pegawai RSUD" Then
        dgPegawaiRSUD.Visible = True
        strSQL = "SELECT NamaLengkap, JenisKelamin, TempatLahir, TglLahir,KdTitle FROM DataPegawai WHERE NamaLengkap like'" & txtNamaPasien.Text & "%'ORDER BY NamaLengkap"
        Call msubRecFO(rs, strSQL)
        Set dgPegawaiRSUD.DataSource = rs
        With dgPegawaiRSUD
            .Columns(0).Width = 3300
            .Columns(1).Width = 0
            .Columns(2).Width = 0
            .Columns(3).Width = 0
            .Columns(4).Width = 0
            .Top = 3480
            .Left = 1680
        End With
    End If
    If chkPegawaiToPasien.value = vbChecked And cboPegawaiToPasien.Text = "Keluarga Pegawai" Then
        dgKeluargaPegawai.Visible = True
        strSQL = "SELECT NamaKeluarga, JenisKelamin, TglLahir, NamaHubungan, NamaPegawai, NoUrut,IdPegawai,KdHubungan FROM    V_KeluargaPegawai" & _
        " WHERE NamaKeluarga like'" & txtNamaPasien.Text & "%'ORDER BY NamaKeluarga"
        Call msubRecFO(rs, strSQL)
        Set dgKeluargaPegawai.DataSource = rs
        With dgKeluargaPegawai
            .Columns("NamaIbuBayi").Width = 2000
            .Columns("JKBayi").Width = 600
            .Columns("JKBayi").Caption = "SEX"
            .Columns("TglLahir").Width = 1700
            .Columns("NoUrutBayiLahir").Width = 1300
            .Columns("Tahun").Width = 0
            .Columns("Bulan").Width = 0
            .Columns("Hari").Width = 0
            .Columns("Alamat").Width = 0
            .Columns("RTRW").Width = 0
            .Columns("Telepon").Width = 0
            .Columns("Kelurahan").Width = 0
            .Columns("Kecamatan").Width = 0
            .Columns("Kota").Width = 0
            .Columns("Propinsi").Width = 0
            .Top = 3480
            .Left = 1680
        End With
    End If
    If chkCariBayi.value = vbChecked Then
        dgDaftarBayiRSUD.Visible = True
        Set rs = Nothing
'        strSQL = "SELECT  NamaIbuBayi, JKBayi, TglLahir, NoUrutBayiLahir,Tahun,Bulan,Hari,Alamat,RTRW,Telepon,Kelurahan,Kecamatan,Kota,Propinsi From [dbo].[V_DaftarNamaIbuBersalinNew] " & _
'        " WHERE NamaIbuBayi LIKE '%" & txtNamaPasien.Text & "%'"
        strSQL = "SELECT NoCM, NamaIbuBayi, Alamat, Telepon, Propinsi, Kota, Kecamatan, Kelurahan, RTRW, Agama, Suku From [dbo].[V_DaftarNamaIbuBersalinNew] " & _
        " WHERE NamaIbuBayi LIKE '%" & txtNamaPasien.Text & "%'"
        Call msubRecFO(rs, strSQL)
        Set dgDaftarBayiRSUD.DataSource = rs
        With dgDaftarBayiRSUD
            .Columns("NoCM").Width = 1000
            .Columns("NamaIbuBayi").Width = 3500
            .Columns("Alamat").Width = 1500
            .Columns("Telepon").Width = 1000
            .Columns("Propinsi").Width = 1000
            .Columns("Kota").Width = 1000
            .Columns("Kecamatan").Width = 1000
            .Columns("Kelurahan").Width = 1000
            .Columns("RTRW").Width = 1000
            .Columns("Agama").Width = 1000
            .Columns("Suku").Width = 1000
            .Top = 3720
            .Left = 1680
        End With
'        Call subLoadBayi
    End If
        
    If chkCariNamaPasien.value = vbChecked Then
        If meTglLahir.Text = "__/__/____" Then
'            strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu, Alamat " & _
'                     "FROM         Pasien INNER JOIN " & _
'                     "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where (NamaLengkap Like '%" & txtNamaPasien.Text & "%' And Alamat Like '%" & txtAlamat.Text & "%') or NoIdentitas = '%" & txtNoIdentitas.Text & "%' "
            strSQL = "SELECT TOP 100 Pasien.NoCM , Pasien.NamaLengkap , Pasien.JenisKelamin AS JK , Pasien.TglLahir , DetailPasien.NamaIbu , Alamat " & _
                        "FROM Pasien " & _
                        "INNER JOIN DetailPasien ON Pasien.NoCM = DetailPasien.NoCM " & _
                        "WHERE (NamaLengkap LIKE '%" & txtNamaPasien.Text & "%') ORDER BY NamaLengkap"
                     Set rs = Nothing
                     rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
               ' Call msubRecFO(rs, strSQL)
                Set dgCariNamaPasien.DataSource = rs
                With dgCariNamaPasien
                    .Columns(0).Width = 1000
                    .Columns(0).Caption = "NoCM"
                    .Columns(1).Width = 2500
                    .Columns(1).Caption = "Nama Lengkap"
                    .Columns(2).Width = 500
                    .Columns(2).Caption = "JK"
                    .Columns(3).Width = 1200
                    .Columns(3).Caption = "Tgl Lahir"
                    .Columns(4).Width = 2500
                    .Columns(4).Caption = "Nama Ibu"
                End With
        Else
            strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu,Alamat " & _
                     "FROM         Pasien INNER JOIN " & _
                     "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where (NamaLengkap Like '%" & txtNamaPasien.Text & "%' And Alamat Like '%" & txtAlamat.Text & "%') and (NoIdentitas = '%" & txtNoIdentitas.Text & "%' or TglLahir = '" & Format(meTglLahir, "yyyy/MM/dd") & "') "
                     Set rs = Nothing
                     rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
               ' Call msubRecFO(rs, strSQL)
                Set dgCariNamaPasien.DataSource = rs
                With dgCariNamaPasien
                    .Columns(0).Width = 1000
                    .Columns(0).Caption = "NoCM"
                    .Columns(1).Width = 2500
                    .Columns(1).Caption = "Nama Lengkap"
                    .Columns(2).Width = 500
                    .Columns(2).Caption = "JK"
                    .Columns(3).Width = 1200
                    .Columns(3).Caption = "Tgl Lahir"
                    .Columns(4).Width = 2500
                    .Columns(4).Caption = "Nama Ibu"
                End With
        End If
    End If
    
End Sub

Private Sub txtNamaPasien_LostFocus()
    Dim BfKoma As String
    Dim AfKoma As String
    Dim iKoma As Integer
    iKoma = InStr(txtNamaPasien.Text, ",")
    If iKoma > 0 Then
        iKoma = iKoma - 1
        BfKoma = StrConv(Mid(txtNamaPasien, 1, iKoma), vbUpperCase)
        AfKoma = Mid(txtNamaPasien, iKoma + 1, Len(txtNamaPasien.Text) - iKoma)
        txtNamaPasien.Text = BfKoma & AfKoma
    Else
        If chkCariBayi.value = 0 Then txtNamaPasien.Text = StrConv(txtNamaPasien.Text, vbUpperCase)
    End If
End Sub

Private Sub txtNamaPJ_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        dcHubungan.SetFocus
    End If
End Sub

Private Sub TxtNoCM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        strSQL = "SELECT NoCM, Title + ' ' + [Nama Lengkap] AS NamaPasien FROM V_CariPasien WHERE ([No. CM] = '" & txtNoCM.Text & "' )"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
            MsgBox "No. CM tersebut sudah dipakai " & rs("NamaPasien").value & "", vbExclamation, "Validasi"
            Exit Sub
        Else
            If cboNamaDepan.Enabled = True Then cboNamaDepan.SetFocus
        End If
    End If
    If KeyAscii = vbKeyBack Then Exit Sub
    If KeyAscii = 13 Then Exit Sub
'    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
'    If KeyAscii = Asc(",") Then Exit Sub
'    If KeyAscii = Asc(".") Then Exit Sub
    
    'tidak bisa untuk koma dan titik
    If KeyAscii = 44 Or KeyAscii = 46 Or KeyAscii = 47 Then KeyAscii = 0


    'diganti karena nocm di malinau pakai - dadan 01062017
    If KeyAscii < 45 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtNoCM_LostFocus()
    If txtNoCM.Text = "" Then Exit Sub
    If Len(txtNoCM.Text) > 8 Or Len(txtNoCM.Text) < 8 Then
        MsgBox "Format No.RM salah, No.RM harus 8 digit", vbCritical, "Validasi"
        Exit Sub
    End If
    Call TxtNoCM_KeyPress(13)
'    If txtNoCM.Text = "" Then Exit Sub
'    If Mid(Trim(txtNoCM.Text), 1, 1) = "-" Or Mid(Trim(txtNoCM.Text), 2, 1) = "-" Or Mid(Trim(txtNoCM.Text), 4, 1) = "-" Or Mid(Trim(txtNoCM.Text), 5, 1) = "-" Or Mid(Trim(txtNoCM.Text), 7, 1) = "-" Or Mid(Trim(txtNoCM.Text), 8, 1) = "-" Then
'        MsgBox "Format No.RM salah", vbCritical, "Validasi"
'        txtNoCM.SetFocus
'        Exit Sub
'    End If
'
'    If Mid(Trim(txtNoCM.Text), 3, 1) <> "-" Or Mid(Trim(txtNoCM.Text), 6, 1) <> "-" Or Len(Trim(txtNoCM.Text)) <> 8 Then
'        MsgBox "Format No.RM salah", vbCritical, "Validasi"
'        txtNoCM.SetFocus
'        Exit Sub
'    End If

    
End Sub

Private Sub txtNoIdentitas_GotFocus()
'Call ValidateKartuPesertaNIK
    dgDaftarBayiRSUD.Visible = False
End Sub

Private Sub txtNoIdentitas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cboJnsKelaminPasien.Enabled = False Then
            txtTempatLahir.SetFocus
        Else
            cboJnsKelaminPasien.SetFocus
        End If
    End If
    
    If chkCariNamaPasien.value = vbChecked Then
        If meTglLahir.Text = "__/__/____" Then
            strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu " & _
                     "FROM         Pasien INNER JOIN " & _
                     "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where NamaLengkap Like '%" & txtNamaPasien.Text & "%' or NoIdentitas = '%" & txtNoIdentitas.Text & "%' "
                     Set rs = Nothing
                     rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
               ' Call msubRecFO(rs, strSQL)
                Set dgCariNamaPasien.DataSource = rs
                With dgCariNamaPasien
                    .Columns(0).Width = 1000
                    .Columns(0).Caption = "NoCM"
                    .Columns(1).Width = 2500
                    .Columns(1).Caption = "Nama Lengkap"
                    .Columns(2).Width = 500
                    .Columns(2).Caption = "JK"
                    .Columns(3).Width = 1200
                    .Columns(3).Caption = "Tgl Lahir"
                    .Columns(4).Width = 2500
                    .Columns(4).Caption = "Nama Ibu"
                End With
        Else
            strSQL = "SELECT     Pasien.NoCM, Pasien.NamaLengkap, Pasien.JenisKelamin AS JK, Pasien.TglLahir, DetailPasien.NamaIbu " & _
                     "FROM         Pasien INNER JOIN " & _
                     "DetailPasien ON Pasien.NoCM = DetailPasien.NoCM where NamaLengkap Like '%" & txtNamaPasien.Text & "%' or NoIdentitas = '%" & txtNoIdentitas.Text & "%' or TglLahir = '" & Format(meTglLahir, "yyyy/MM/dd") & "' "
                     Set rs = Nothing
                     rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
               ' Call msubRecFO(rs, strSQL)
                Set dgCariNamaPasien.DataSource = rs
                With dgCariNamaPasien
                    .Columns(0).Width = 1000
                    .Columns(0).Caption = "NoCM"
                    .Columns(1).Width = 2500
                    .Columns(1).Caption = "Nama Lengkap"
                    .Columns(2).Width = 500
                    .Columns(2).Caption = "JK"
                    .Columns(3).Width = 1200
                    .Columns(3).Caption = "Tgl Lahir"
                    .Columns(4).Width = 2500
                    .Columns(4).Caption = "Nama Ibu"
                End With
        End If
    End If
End Sub

Private Sub txtNoIdentitas_LostFocus()
    txtNoIdentitas = StrConv(txtNoIdentitas, vbProperCase)
End Sub

Private Sub txtNoRumah_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'Call ValidateKartuPesertaNIK
        txtTelepon.SetFocus
    End If
End Sub

Private Sub txtNoRumahPJ_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtTeleponPJ.SetFocus
    End If
End Sub

Private Sub txtTahun_Change()
    Dim dTglLahir As Date
'    If (HitungTanggalFromDatePicker = True) Then Exit Sub
    If txtTahun = "" Then txtBulan.SetFocus: Exit Sub
    If txtBulan.Text = "" And txtHari.Text = "" Then
        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), Date)
    ElseIf txtBulan.Text <> "" And txtHari.Text <> "" Then
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), dTglLahir)

'        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
'        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
'        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
    ElseIf txtBulan.Text = "" And txtHari.Text <> "" Then
        dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
    ElseIf txtBulan.Text <> "" And txtHari.Text = "" Then
        dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), Date)
        dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
    End If
    meTglLahir.Text = dTglLahir

End Sub

Private Sub txtTahun_KeyPress(KeyAscii As Integer)
    Dim dTglLahir As Date
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        If txtTahun = "" Then txtBulan.SetFocus: Exit Sub
        If txtBulan.Text = "" And txtHari.Text = "" Then
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), Date)
        ElseIf txtBulan.Text <> "" And txtHari.Text <> "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), dTglLahir)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        ElseIf txtBulan.Text = "" And txtHari.Text <> "" Then
            dTglLahir = DateAdd("d", -1 * CInt(txtHari.Text), Date)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        ElseIf txtBulan.Text <> "" And txtHari.Text = "" Then
            dTglLahir = DateAdd("m", -1 * CInt(txtBulan.Text), Date)
            dTglLahir = DateAdd("yyyy", -1 * CInt(txtTahun.Text), dTglLahir)
        End If
        meTglLahir.Text = dTglLahir
        txtBulan.SetFocus
    End If
End Sub

Private Sub txtTelepon_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtKelurahan.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtTeleponPJ_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        txtKelurahanPJ.SetFocus
    End If
End Sub

Private Sub txtTempatLahir_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then meTglLahir.SetFocus
    Call SetKeyPressToChar(KeyAscii)
End Sub

Private Sub txtTempatLahir_LostFocus()
    txtTempatLahir = StrConv(txtTempatLahir, vbProperCase)
End Sub

'untuk cek validasi
Private Function funcCekValidasi() As Boolean
    If cboNamaDepan.Text = "" Then
        MsgBox "Titel Pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        cboNamaDepan.SetFocus
        Exit Function
    End If
    If txtNamaPasien.Text = "" Then
        MsgBox "Nama Pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        txtNamaPasien.SetFocus
        Exit Function
    End If
    If meTglLahir.Text = "__/__/____" Then
        MsgBox "Tanggal Lahir Pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        meTglLahir.SetFocus
        Exit Function
    End If
    If cboJnsKelaminPasien.Text = "" Then
        MsgBox "Jenis Kelamin Pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        cboJnsKelaminPasien.SetFocus
        Exit Function
    End If
    If Trim(txtTelepon.Text) <> "" Then
        If Len(txtTelepon.Text) < 8 Then
            MsgBox "Telepon Pasien harus diisi (Min: 8 digit)", vbExclamation, "Validasi"
            funcCekValidasi = False
            txtTelepon.SetFocus
            Exit Function
        End If
    End If
    
    If dcstsPernikahan = "" Then
        MsgBox "Status perkawinan pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        dcstsPernikahan.SetFocus
        Exit Function
    End If
    
    If dcAgama = "" Then
        MsgBox "Agama pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        dcAgama.SetFocus
        Exit Function
    End If
    
    If dcSuku = "" Then
        MsgBox "Suku pasien harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        dcSuku.SetFocus
        Exit Function
    End If
    
    Call msubRecFO(rs, "SELECT kdsuku,Suku FROM Suku where StatusEnabled='1' and Suku like '%" & dcSuku.Text & "%' Order By Suku")
    If rs.EOF = True Then
        MsgBox "Suku pasien tidak ada yang sesuai", vbExclamation, "Validasi"
        funcCekValidasi = False
        dcSuku.Text = ""
        dcSuku.SetFocus
        Exit Function
    End If
    
    funcCekValidasi = True
End Function

'Store procedure untuk mengisi identitas pasien

Private Sub sp_IdentitasPasien(ByVal adoCommand As ADODB.Command)
On Error GoTo errLoad
    
    Dim strLokal As String
    Set adoCommand = New ADODB.Command
    
    Const angka = "01234567891011121314151617181920"
   ' Const huruf = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ "
    
        
    If InStr(angka, (strBanyakNoCM)) = 0 Then
       MsgBox "Ada kesalahan dalam inputan banyaknya NoCM pada Sistem Administrator", vbCritical, "Validasi"
       ValNoCM = False
       Exit Sub
    End If
    
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoRegister", adVarChar, adParamInput, IIf(strBanyakNoCM = 0, 12, strBanyakNoCM), IIf(Trim(txtNoCM.Text) = "", Null, Trim(txtNoCM.Text)))
        If txtNoIdentitas.Text <> "" Then
            .Parameters.Append .CreateParameter("NoIdentitas", adVarChar, adParamInput, 20, Trim(txtNoIdentitas.Text))
        Else
            .Parameters.Append .CreateParameter("NoIdentitas", adVarChar, adParamInput, 20, Null)
        End If
        .Parameters.Append .CreateParameter("TglDaftarMembership", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("TitlePasien", adVarChar, adParamInput, 6, cboNamaDepan.Text)
        .Parameters.Append .CreateParameter("NamaLengkap", adVarChar, adParamInput, 50, Trim(txtNamaPasien.Text))
        .Parameters.Append .CreateParameter("NamaPanggilan", adVarChar, adParamInput, 50, Null)
        If txtTempatLahir.Text <> "" Then
            .Parameters.Append .CreateParameter("TempatLahir", adVarChar, adParamInput, 25, Trim(txtTempatLahir.Text))
        Else
            .Parameters.Append .CreateParameter("TempatLahir", adVarChar, adParamInput, 25, Null)
        End If
        .Parameters.Append .CreateParameter("TglLahir", adDate, adParamInput, , Format(meTglLahir.Text, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("JenisKelamin", adChar, adParamInput, 1, Left(cboJnsKelaminPasien.Text, 1))
        If txtAlamat.Text <> "" Then
            .Parameters.Append .CreateParameter("Alamat", adVarChar, adParamInput, 100, Trim(txtAlamat.Text))
        Else
            .Parameters.Append .CreateParameter("Alamat", adVarChar, adParamInput, 100, Null)
        End If
        If txtTelepon.Text <> "" Then
            .Parameters.Append .CreateParameter("Telepon", adVarChar, adParamInput, 15, Trim(txtTelepon.Text))
        Else
            .Parameters.Append .CreateParameter("Telepon", adVarChar, adParamInput, 15, "123123123123")
        End If
        If txtPropinsi.Text <> "" Then
            .Parameters.Append .CreateParameter("Propinsi", adVarChar, adParamInput, 50, Trim(txtPropinsi.Text))
        Else
            .Parameters.Append .CreateParameter("Propinsi", adVarChar, adParamInput, 50, Null)
        End If
        If txtKota.Text <> "" Then
            .Parameters.Append .CreateParameter("Kota", adVarChar, adParamInput, 50, Trim(txtKota.Text))
        Else
            .Parameters.Append .CreateParameter("Kota", adVarChar, adParamInput, 50, Null)
        End If
        If txtKecamatan.Text <> "" Then
            .Parameters.Append .CreateParameter("Kecamatan", adVarChar, adParamInput, 50, Trim(txtKecamatan.Text))
        Else
            .Parameters.Append .CreateParameter("Kecamatan", adVarChar, adParamInput, 50, Null)
        End If
        If txtKecamatan.Text <> "" Then
            .Parameters.Append .CreateParameter("Kelurahan", adVarChar, adParamInput, 50, Trim(txtKelurahan.Text))
        Else
            .Parameters.Append .CreateParameter("Kelurahan", adVarChar, adParamInput, 50, Null)
        End If
        If meRTRW.Text <> "__/__" Then
            .Parameters.Append .CreateParameter("RTRW", adVarChar, adParamInput, 5, meRTRW.Text)
        Else
            .Parameters.Append .CreateParameter("RTRW", adVarChar, adParamInput, 5, Null)
        End If
        If txtKodePos.Text <> "" Then
            .Parameters.Append .CreateParameter("KodePos", adChar, adParamInput, 5, Trim(txtKodePos.Text))
        Else
            .Parameters.Append .CreateParameter("KodePos", adChar, adParamInput, 5, Null)
        End If
        .Parameters.Append .CreateParameter("OutputNoRegister", adVarChar, adParamOutput, 12, Null)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("NoRumah", adVarChar, adParamInput, 50, txtNoRumah.Text)
        .Parameters.Append .CreateParameter("IdUpdate", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("NamaPC", adVarChar, adParamInput, 100, Winsock1.LocalHostName)
        .Parameters.Append .CreateParameter("LocalIP", adVarChar, adParamInput, 50, Winsock1.LocalIP)
        
'        If txtNamaPJ.Text <> "" Then
'            .Parameters.Append .CreateParameter("NoRumahPenanggungJawab", adVarChar, adParamInput, 50, txtNoRumahPJ.Text)
'        End If
        
        .ActiveConnection = dbConn
        
        .CommandText = "AU_PasienPenunjang"
        .CommandType = adCmdStoredProc
'        dbConn.BeginTrans
        .Execute
'        dbConn.RollbackTrans
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data Pasien", vbCritical, "Validasi"
        Else
            MsgBox "Data pasien baru berhasil disimpan", vbInformation, "Informasi"
            ValNoCM = True

            If Trim(.Parameters("OutputNoRegister").value) = "CMMAX" Then
                MsgBox "NoCM Tidak dapat melebihi 12 Digit" & vbNewLine _
                & "Hubungi administrator dan laporkan pesan tersebut" & vbNewLine _
                & Err.Number & " - " & Err.Description, vbCritical, "Validasi"
                Exit Sub
            End If
            
            If Not IsNull(.Parameters("OutputNoRegister").value) Then mstrNoCM = .Parameters("OutputNoRegister").value
            If Len(mstrNoCM) = 0 Then
                strLokal = "SELECT NoCM from Pasien where namaLengkap = '" & Trim(txtNamaPasien.Text) & "' and TglLahir = '" & Format(meTglLahir.Text, "yyyy/MM/dd HH:mm:ss") & "' and TglDaftarMembership = '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "'"
                Call msubRecFO(rs, strLokal)
                txtNoCM.Text = rs("NoCM").value
            Else
                txtNoCM.Text = mstrNoCM
            End If
            Call Add_HistoryLoginActivity("AU_Pasien")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

'untuk membersihkan data pasien
Private Sub subClearData()
    On Error Resume Next
    txtNoCM.Text = ""
    chkPegawaiToPasien.value = 0
    cboPegawaiToPasien.ListIndex = -1
    cboPegawaiToPasien.Visible = False
    
    cboNamaDepan.ListIndex = -1
    txtNamaPasien.Text = ""
    txtNoIdentitas.Text = ""
    cboJnsKelaminPasien.ListIndex = -1
    txtTempatLahir.Text = ""
    meTglLahir.Text = "__/__/____"
    txtTahun.Text = ""
    txtBulan.Text = ""
    txtHari.Text = ""
    txtAlamat.Text = ""
    meRTRW.Text = "00/00"
    meRTRWPJ.Text = "00/00"
    txtTelepon.Text = ""

    txtKodePos.Text = ""
    txtFormPengirim.Text = Me.Name
    txtNoReservasi.Text = ""
    
    j = 0
    dtpTglPendaftaran.value = Now
    'dtpTglPendaftaran.SetFocus
    chkPegawaiToPasien.Enabled = True
    
    dcAgama.Text = ""
    txtKelurahan.Text = ""
    txtKecamatan.Text = ""
    txtKota.Text = ""
    txtPropinsi.Text = ""
    
End Sub

'untuk enable/disable button reg
Private Sub subEnableButtonReg(blnStatus As Boolean)
    cmdDetailPasien.Enabled = blnStatus
    cmdRegMRS.Enabled = blnStatus
    cmdSimpan.Enabled = Not blnStatus
End Sub

'untuk enable/disable button reg
Private Sub subVisibleButtonReg(blnStatus As Boolean)
    cmdTambah.Visible = blnStatus
    cmdRegMRS.Enabled = blnStatus
End Sub

'untuk load data pasien yg sudah pernah didaftarkan
Public Sub subLoadDataPasien(strInput As String)
    On Error GoTo errLoad

    Dim strSQLLoadPasien As String
    Dim rsLoadPasien As New ADODB.recordset
'    If bolforPasienAsuransi = False Then
'      strSQLLoadPasien = "SELECT * FROM Pasien WHERE NoCM = '" & strInput & "'"
'    Else
      strSQLLoadPasien = "SELECT * FROM Pasien WHERE NoCM = '" & "" & "'"
'    End If
    Set rsLoadPasien = Nothing
    rsLoadPasien.Open strSQLLoadPasien, dbConn, adOpenForwardOnly, adLockReadOnly
    If rsLoadPasien.EOF = True Then Exit Sub

    txtNoCM.Text = mstrNoCM
    dtpTglPendaftaran.MaxDate = Now
'    dtpTglPendaftaran.value = rsLoadPasien.Fields("TglDaftarMembership").value
    cboNamaDepan.Text = rsLoadPasien.Fields("Title").value
    txtNamaPasien.Text = rsLoadPasien.Fields("NamaLengkap").value
    If Not IsNull(rsLoadPasien.Fields("NoIdentitas").value) Then txtNoIdentitas.Text = rsLoadPasien.Fields("NoIdentitas").value
    If rsLoadPasien.Fields("JenisKelamin").value = "L" Then
        cboJnsKelaminPasien.ListIndex = 0
    ElseIf rsLoadPasien.Fields("JenisKelamin").value = "P" Then
        cboJnsKelaminPasien.ListIndex = 1
    End If
    If Not IsNull(rsLoadPasien.Fields("TempatLahir").value) Then txtTempatLahir.Text = rsLoadPasien.Fields("TempatLahir").value
    meTglLahir.Text = Format(rsLoadPasien.Fields("TglLahir").value, "dd/MM/yyyy")
    If Not IsNull(rsLoadPasien.Fields("Alamat").value) Then txtAlamat.Text = rsLoadPasien.Fields("Alamat").value
    If Not IsNull(rsLoadPasien.Fields("RTRW").value) Then
        If Len(rsLoadPasien.Fields("RTRW").value) = 5 And InStr(1, rsLoadPasien.Fields("RTRW").value, "/") = 3 Then
            meRTRW.Text = rsLoadPasien.Fields("RTRW").value
        Else
            If InStr(1, rsLoadPasien.Fields("RTRW").value, "/") = 0 Then
                meRTRW.Text = Format(Left(rsLoadPasien.Fields("RTRW").value, Len(rsLoadPasien.Fields("RTRW").value) / 2), "00") & "/" & Format(Right(rsLoadPasien.Fields("RTRW").value, Len(rsLoadPasien.Fields("RTRW").value) / 2), "00")
            Else
                meRTRW.Text = Format(Left(rsLoadPasien.Fields("RTRW").value, InStr(1, rsLoadPasien.Fields("RTRW").value, "/") - 1), "00") & "/" & Format(Right(rsLoadPasien.Fields("RTRW").value, Len(rsLoadPasien.Fields("RTRW").value) - InStr(1, rsLoadPasien.Fields("RTRW").value, "/")), "00")
            End If
        End If
    End If
    
    
'    If Not IsNull(rsLoadPasien.Fields("namapanggilan").value) Then txtNamaPanggilan.Text = rsLoadPasien.Fields("namapanggilan").value
    
    
    strSQL2 = "Select * from DetailPasien where NoCM = '" & strInput & "'"
    Call msubRecFO(rs2, strSQL2)
    If (Not rs2.EOF) Then
'        If Not IsNull(rs2.Fields("NoKK").value) Then txtNoKK.Text = rs2.Fields("NoKK").value
'        If Not IsNull(rs2.Fields("NamaKepalaKeluarga").value) Then txtKepalaKeluarga.Text = rs2.Fields("NamaKepalaKeluarga").value
'        If Not IsNull(rs2.Fields("NamaIbu").value) Then txtIbuKandung.Text = rs2.Fields("NamaIbu").value
    End If
    'KINGKONG
    If Not IsNull(rsLoadPasien.Fields("Telepon").value) Then txtTelepon.Text = rsLoadPasien.Fields("Telepon").value
    If Not IsNull(rsLoadPasien.Fields("Propinsi").value) Then txtPropinsi.Text = rsLoadPasien.Fields("Propinsi").value
    
    If Not IsNull(rsLoadPasien.Fields("Kota").value) Then txtKota.Text = rsLoadPasien.Fields("Kota").value
'     Call subLoadDataWilayah("kota")
    If Not IsNull(rsLoadPasien.Fields("Kecamatan").value) Then txtKecamatan.Text = rsLoadPasien.Fields("Kecamatan").value
'     Call subLoadDataWilayah("kecamatan")
    If Not IsNull(rsLoadPasien.Fields("Kelurahan").value) Then txtKelurahan.Text = rsLoadPasien.Fields("Kelurahan").value
'     Call subLoadDataWilayah("desa")
    If Not IsNull(rsLoadPasien.Fields("KodePos").value) Then txtKodePos.Text = rsLoadPasien.Fields("KodePos").value
  
  
  If bolDetailPasien = True Then
     strSQL = "Select * from Pasien where NoCM = '" & strInput & "'"
    Call msubRecFO(rs, strSQL)
    If Not IsNull(rs.Fields("Propinsi").value) Then txtPropinsi.Text = rs.Fields("Propinsi").value
    If Not IsNull(rsLoadPasien.Fields("Kota").value) Then txtKota.Text = rsLoadPasien.Fields("Kota").value
    If Not IsNull(rsLoadPasien.Fields("Kecamatan").value) Then txtKecamatan.Text = rsLoadPasien.Fields("Kecamatan").value
    If Not IsNull(rsLoadPasien.Fields("Kelurahan").value) Then txtKelurahan.Text = rsLoadPasien.Fields("Kelurahan").value
  End If
    
    Call meTglLahir_KeyPress(13)
    Set rsLoadPasien = Nothing

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub subPrintRegistrasiBarcode()
'Public Sub subPrintRegistrasiBarcode(NamaPasien As String, NoCM As String, Alamat As String, strJK As String)
    On Error GoTo errLoad
    Dim PosAwal, PosTamb, Hal As Double
    Dim mstrNoCMBar As String
    Dim tmpXY As String
    Dim AKe12, AKe34, AKe56, AKe78, RMwTitik As String

    If cmdSimpan.Enabled = True Then Exit Sub
    
    'Versi Tabel SettingDataUmum
'    Call msubRecFO(rs, "SELECT NamaPrinterBarcode FROM SettingDataUmum")
'    If IsNull(rs("NamaPrinterBarcode")) Then
'        MsgBox "Nama printer barcode kosong", vbExclamation, "Informasi"
'        Exit Sub
'    End If
    '---------------------------
    
    '-------------------------
    Dim tempPrint As String
    Call msubRecFO(rsCek, "SELECT Value FROM dbo.SettingGlobal WHERE Prefix = 'RefPrinterKartu'")
    If UCase(rsCek("Value").value) = UCase("regedit") Then
        tempPrint = GetStringValue("HKEY_CURRENT_USER\Software\Medifirst2000\Standard", "Kartu")
        If Right(tempPrint, 1) <> "#" Then tempPrint = Replace(tempPrint, Right(tempPrint, 1), "") 'Replace karakter aneh di belakang nama printer (karakter unik # dibutuhkan)
    Else
        tempPrint = ReadINI("Default Printer", "PrinterKartu", "", "C:\SettingPrinter.ini")
        If tempPrint <> "" Then tempPrint = IIf(Mid(tempPrint, Len(tempPrint), 1) = ";", Replace(tempPrint, ";", ""), tempPrint) 'Replace titik koma, karena Looping dan Percabangan di bawah gak butuh titik koma
    End If
    '-------------------------
    
    
    cbojnsPrinter.Clear
    For Each subPrinterZebra In Printers
        cbojnsPrinter.AddItem subPrinterZebra.DeviceName
        
        'Versi Tabel SettingDataUmum
'        If Right(subPrinterZebra.DeviceName, Len(rs("NamaPrinterBarcode"))) = rs("NamaPrinterBarcode") Then '"Zebra ZXP Series 3 USB Card Printer" Then
'            X = rs("NamaPrinterBarcode")
'            Exit For
'        End If
        '----------------------------
        
        'Versi SettingPrinter.ini
        Dim printer_temp As String
        printer_temp = subPrinterZebra.DeviceName
'        If printer_temp = tempPrint Then
        If printer_temp = tempPrint Then
            x = tempPrint
            Exit For
        End If
        '------------------------
    
    Next
        
    If x = "" Then Exit Sub
    tmpXY = x
    If subPrinterZebra.DeviceName = x Then
        Set Printer = subPrinterZebra
    ElseIf subPrinterZebra.DeviceName = tmpXY Then
        Set Printer = subPrinterZebra
    Else
        MsgBox "Printer barcode tidak terdeteksi, harap periksa lagi", vbInformation, "Informasi"
        Exit Sub
    End If
    
    Set Barcode39 = New clsBarCode39
    PosAwal = 100 'pos awal ???
    PosTamb = 0
    Hal = 1
    
    Printer.CurrentY = PosTamb
    Printer.Orientation = vbPRORLandscape
'    'print nama rs
'    Printer.Print ""
'    Printer.CurrentX = 100
'    Printer.FontName = "Tahoma"
'    Printer.Font.Size = 12
'    Printer.Font.Bold = True
'    Printer.Print ""
'
'    'print jalan rs
'    Printer.CurrentX = 100
'    Printer.FontName = "Tahoma"
'    Printer.Font.Size = 9
'    Printer.Font.Bold = False
'    Printer.Print ""
'
'    'print telp
'    Printer.CurrentX = 100
'    Printer.FontName = "Tahoma"
'    Printer.Font.Size = 9
'    Printer.Font.Bold = False
'    Printer.Print ""
'
'    Printer.CurrentX = 100
'    Printer.FontName = "Tahoma"
'    Printer.Font.Size = 9
'    Printer.Font.Bold = False
'    Printer.Print ""
    
'    Printer.CurrentX = 100
'    Printer.FontName = "Tahoma"
'    Printer.Font.Size = 9
'    Printer.Font.Bold = False
'    Printer.Print ""
    
'    mstrNoCMBar = Left(dgpasien.Columns("No. CM"), 2) & "-" & Mid(dgpasien.Columns("No. CM"), 3, 2) & "-" & Right(dgpasien.Columns("No. CM"), 2)
    'Set No. RM-------------------------------------------------------------------------------------------------------
    mstrNoCMBar = txtNoCM.Text
    AKe12 = Mid(mstrNoCMBar, 1, 2)
    AKe34 = Mid(mstrNoCMBar, 3, 2)
    AKe56 = Mid(mstrNoCMBar, 5, 2)
    AKe78 = Mid(mstrNoCMBar, 7, 2)
    RMwTitik = AKe12 & "." & AKe34 & "." & AKe56 & "." & AKe78
'    Printer.CurrentX = 350 '650
    Printer.CurrentX = iX_DMK
    Printer.CurrentY = iY_DMK
    Printer.Font.Name = "Tahoma"
    Printer.Font.Size = iSize_DMK
    Printer.FontBold = True
    Printer.Print RMwTitik
    '------------------------------------------------------------------------------------------------------------------
    
    'Set String di Bawah Barcode---------------------------------------------------------------------------------------
    Printer.CurrentX = 500
    Printer.Font.Name = "Tahoma"
    Printer.Font.Size = 28
    Printer.FontBold = False
    PosTamb = Printer.CurrentY
'    Printer.Print ""
    
    Printer.CurrentX = 500
'    Printer.CurrentY = Printer.CurrentY + 100
    Printer.FontName = "Tahoma"
    Printer.Font.Size = 9
    Printer.Font.Bold = False
'    Printer.Print ""
    '------------------------------------------------------------------------------------------------------------------
    
    'Set Nama Pasien---------------------------------------------------------------------------------------------------
    Printer.CurrentX = iX_Nama
    Printer.CurrentY = iY_Nama
    Printer.Font.Name = "Tahoma"
    Printer.Font.Size = iSize_Nama
    Printer.Font.Bold = True
    Printer.Print UCase(txtNamaPasien)
    '------------------------------------------------------------------------------------------------------------------
    
    'Set Barcode-------------------------------------------------------------------------------------------------------
    With Barcode39
        .CurrentX = iX_Barcode '275  '400 - 150
        .CurrentY = iY_Barcode '1390 'sip ' jarak barcode dari atas ke bawah makin dikit makin ke atas
        
        .NarrowX = 10 '12 'Val(txtNarrowX.Text)
        .BarcodeHeight = iSize_Barcode 'Val(txtHeight.Text)
        .ShowBox = 0
        .Barcode = mstrNoCMBar
        If .ErrNumber <> 0 Then
            MsgBox "Error: It contain invalid barcode character", vbOKOnly + vbCritical, "Error"
            Exit Sub
        End If
        .Draw Printer
    End With
    '------------------------------------------------------------------------------------------------------------------
     
'    Printer.CurrentX = 500
'    Printer.Font.Name = "Tahoma"
'    Printer.Font.Size = 5
'
'     Printer.Print ""
'
'    'print Alamat Pasien
'    Printer.CurrentX = 300
'    Printer.Font.Name = "Tahoma"
'    Printer.Font.Size = 5
'    'Printer.Font.Bold = True
'    'Printer.Print dgpasien.Columns("Alamat").value
''    Printer.Print dgpasien.Columns("Kelurahan").value & " " & "RT/RW : " & dgpasien.Columns("RT/RW").value & " " & "KEC. " & dgpasien.Columns("Kecamatan").value
'
'    'print Kota Pasien
'    Printer.CurrentX = 300
'    Printer.Font.Name = "Tahoma"
'    Printer.Font.Size = 5
    'Printer.Font.Bold = True
'    Printer.Print dgpasien.Columns("Kota").value

    Printer.EndDoc
Exit Sub
errLoad:
    Call msubPesanError
    Printer.KillDoc
End Sub

Private Sub subPrintLabelDaftar()
On Error GoTo hell

    Dim oXL As Excel.Application
    Dim oWB As Excel.Workbook
    Dim oSheet As Excel.Worksheet
    Dim oRng As Excel.Range
    Dim oResizeRange As Excel.Range
    
    'Buka Excel
    Set oXL = CreateObject("Excel.Application")
    '    oXL.Visible = True
    'Buat Buka Template
    Set oWB = oXL.Workbooks.Open(App.Path & "\LabelPasien.xlsx")
    Set oSheet = oWB.ActiveSheet
    
    strSQL = "SELECT * FROM V_CariPasienDetail  WHERE NoCM = '" & Trim(txtNoCM.Text) & "'"
    
    Call msubRecFO(rs, strSQL)
    If rs.RecordCount = 0 Then
        MsgBox "Data Tidak Ada", vbInformation, "Validasi"
        Screen.MousePointer = vbDefault
        Exit Sub
    Else
        With oSheet
            .Cells(6, 1) = rs("NoCM").value
            .Cells(6, 6) = Format(Now, "dd mmmm yyyy")
            .Cells(6, 7) = Format(Now, "hh:mm:ss")
            
            .Cells(8, 1) = rs("NamaLengkap").value
            .Cells(8, 4) = IIf(IsNull(rs("NamaKeluarga").value), "-", rs("NamaKeluarga").value)
            .Cells(8, 6) = rs("TempatLahir").value + ", " + Format(rs("TglLahir").value, "dd/mm/yyyy ")
            
            .Cells(10, 1) = rs("Umur").value
            .Cells(10, 2) = rs("JenisKelamin").value
            .Cells(10, 3) = IIf(IsNull(rs("GolDarah").value), "-", rs("GolDarah").value)
            .Cells(10, 4) = IIf(IsNull(rs("StatusNikah").value), "-", rs("StatusNikah").value)
            .Cells(10, 5) = IIf(IsNull(rs("Agama").value), "-", rs("Agama").value)
            .Cells(10, 6) = IIf(IsNull(rs("Pekerjaan").value), "-", rs("Pekerjaan").value)
            .Cells(10, 7) = IIf(IsNull(rs("Pendidikan").value), "-", rs("Pendidikan").value)
            
            .Cells(12, 1) = rs("Alamat").value + " " + rs("RTRW").value + " Kel. " + IIf(IsNull(rs("Kelurahan").value), "-", rs("Kelurahan").value) & _
                            " Kec. " + IIf(IsNull(rs("Kecamatan").value), "-", rs("Kecamatan").value) & _
                            " Kota/Kab. " + IIf(IsNull(rs("Kota").value), "-", rs("Kota").value) & _
                            " Propinsi " + IIf(IsNull(rs("Propinsi").value), "-", rs("Propinsi").value) & _
                            " Telepon " + IIf(IsNull(rs("Telepon").value), "-", rs("Telepon").value)
            .Cells(13, 3) = IIf(IsNull(rs("NoIdentitas").value), "-", rs("NoIdentitas").value)
            
            .Cells(15, 1) = IIf(IsNull(rs("NamaSuamiIstri").value), "-", rs("NamaSuamiIstri").value)
            .Cells(15, 4) = IIf(IsNull(rs("NamaAyah").value), "-", rs("NamaAyah").value)
            .Cells(15, 6) = IIf(IsNull(rs("NamaIbu").value), "-", rs("NamaIbu").value)
            
            strSQL5 = "SELECT * FROM KeluargaPasienDetail WHERE NoCM = '" & Trim(txtNoCM.Text) & "'"
            Set rs5 = Nothing
            rs5.Open strSQL5, dbConn, adOpenForwardOnly, adLockReadOnly
            If rs5.EOF = False Then
                .Cells(17, 4) = IIf(IsNull(rs5("PekerjaanKeluarga").value), "-", rs5("PekerjaanKeluarga").value)
                .Cells(17, 1) = IIf(IsNull(rs5("PendidikanKeluarga").value), "-", rs5("PendidikanKeluarga").value)
            End If
            Set rs5 = Nothing

'            .Columns("C").EntireColumn.AutoFit
'            .Columns("G").EntireColumn.AutoFit
'            .Columns("K").EntireColumn.AutoFit
        End With
    oXL.Visible = True
    Screen.MousePointer = vbDefault
    Set oSheet = Nothing
    End If
        
Exit Sub
hell:
End Sub



Private Sub ValidateKartuPesertaNIK()
On Error GoTo hell
    If (Dir("C:\SDK\Dukcapil\Dukcapil\Dukcapil.tlb") <> "") Then
        Dim context As ContextDukcapil
        Set context = New ContextDukcapil
        Dim user_id As String
        Dim password As String
        Dim ip_user As String
        Dim result() As String
        strSQL = "Select  UrlDukcapil, UserID, Pass From bridgingDisdukcapil "
        Call msubRecFO(rs, strSQL)
        context.URL = Trim(rs("UrlDukcapil").value)
        user_id = Trim(rs("UserID").value)
        password = Trim(rs("Pass").value)
        ip_user = Winsock1.LocalIP
                    
'     CariNIK(string NIK, string user_id, string password, string ip_user)
           
        result = context.CariNIK(txtNoIdentitas.Text, user_id, password, ip_user)
    
        Dim i As Long
        Dim a As Long
        Dim tampung As String
        Dim tampung2 As String
        For i = LBound(result) To UBound(result)
            Dim arr() As String
            Dim arr1() As String
            arr = Split(result(i), ":")
            Debug.Print result(i)
'            If result(i) = "RESPON:Data Tidak Ditemukan" Then
'                MsgBox result(i)
'                Exit Sub
'            End If
            If InStr(result(i), "RESPON") > 0 Then
                MsgBox result(i), vbExclamation
                Exit Sub
            End If
            Select Case arr(0)
                    Case "NAMA_LGKP"
                        txtNamaPasien.Text = arr(1)
                    Case "ALAMAT"
                        txtAlamat.Text = arr(1)
                        txtAlamatPJ.Text = arr(1)
'                        txtNoRumah.Text = Right(arr(1), 3)
                    Case "NO_RW"
                      If Len(arr(1)) <> 2 Then
                            If arr(1) = "" Then
                             meRTRW.Text = "00" & "/00"
                            Else
                              meRTRW.Text = "00" & "/0" & arr(1)
                            End If
                      Else
                            meRTRW.Text = "00" & "/" & arr(1)
                       End If
                    Case "NO_RT"
                        If Len(arr(1)) <> 2 Then
                            If arr(1) = "" Then
                                meRTRW.Text = "0" & Right(meRTRW.Text, 3)
                            Else
                                meRTRW.Text = "0" & arr(1) & Right(meRTRW.Text, 3)
                            End If
                        Else
                             meRTRW.Text = arr(1) & Right(meRTRW.Text, 3)
                        End If
                        meRTRWPJ.Text = meRTRW.Text
                    Case "KEC_NAME"
                         txtKecamatan.Text = arr(1)
                         txtKecamatanPJ.Text = arr(1)
                    Case "JENIS_KLMIN"
                        If UCase(arr(1)) = "PEREMPUAN" Then
                            cboNamaDepan.Text = "Ny."
                            cboJnsKelaminPasien.Text = "Perempuan"
                        Else
                            cboNamaDepan.Text = "Tn."
                            cboJnsKelaminPasien.Text = "Laki-Laki"
                        End If
                    Case "KEL_NAME"
                         txtKelurahan.Text = arr(1)
                         txtKelurahanPJ.Text = arr(1)
                    Case "TMPT_LHR"
                         txtTempatLahir.Text = arr(1)
                    Case "TGL_LHR"
                          meTglLahir.Text = "__/__/____"
                          meTglLahir.Text = Right(arr(1), 2) & "/" & Mid(arr(1), 6, 2) & "/" & Left(arr(1), 4)
                          meTglLahir_LostFocus
                    Case "PROP_NAME"
                        txtPropinsi.Text = arr(1)
                        txtPropinsiPJ.Text = arr(1)
                    Case "KAB_NAME"
                        txtKota.Text = arr(1)
                        txtKotaPJ.Text = arr(1)
                        
'                    Case "STATUS_KAWIN"
'                         cboStsPernikahan.Text = arr(1)

                    Case "AGAMA"
                        dcAgama.Text = UCase(arr(1))
'
'                    Case "GOL_DARAH"
'                         cboGD.Text = arr(1)
'                    Case "JENIS_PKRJN"
'                          dcPekerjaan.Text = arr(1)
'                    Case "NAMA_LGKP_AYAH"
'                         txtNamaPJ.Text = arr(1)
'                         dcHubungan.Text = "Keluarga"
'
                    
                    
                   
            End Select
           
        Next i
        dcWarganegara.Text = "WNI"
        DTPicker2.value = Now
        Call sp_RincianNIK("a")
 
    
    Else
        MsgBox "Koneksi Bridging Bermasalah", vbCritical, "Validasi"
    End If
Exit Sub
hell:
MsgBox "Koneksi Bridging Bermasalah"
'Resume 0
End Sub
Private Function sp_RincianNIK(Status As String) As Boolean
 On Error GoTo errLoad
    sp_RincianNIK = True
    Dim adoCommand As ADODB.Command
    Set adoCommand = New ADODB.Command

    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NIK", adVarChar, adParamInput, 20, txtNoIdentitas.Text)
        .Parameters.Append .CreateParameter("Tanggalambil", adDate, adParamInput, , Format(DTPicker2, "yyyy/MM/dd HH:mm:ss"))
        If txtNoCM.Text = "" Then
            .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 20, Null)
        Else
            .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 20, txtNoCM.Text)
        End If
        .Parameters.Append .CreateParameter("JK", adVarChar, adParamInput, 10, cboJnsKelaminPasien.Text)
        .Parameters.Append .CreateParameter("status", adChar, adParamInput, 1, Status)
        .Parameters.Append .CreateParameter("nama", adVarChar, adParamInput, 50, txtNamaPasien.Text)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_RincianNIK"
        .CommandType = adCmdStoredProc
        .Execute

         If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam penyimpanan detail NIK", vbCritical, "Validasi"
            sp_RincianNIK = False
        Else
            Call Add_HistoryLoginActivity("Add_RincianNIK")
        End If

        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    sp_RincianNIK = False
    'Resume 0
End Function


