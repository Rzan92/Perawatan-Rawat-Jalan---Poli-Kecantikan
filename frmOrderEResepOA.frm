VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form frmOrderEresepOA 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Order Pelayanan Obat & Alkes"
   ClientHeight    =   9075
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   18735
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmOrderEResepOA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   18735
   Begin MSDataGridLib.DataGrid dgKeteranganPakai 
      Height          =   1935
      Left            =   5040
      TabIndex        =   80
      Top             =   -1320
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   3413
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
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
   Begin MSDataGridLib.DataGrid dgNamaBarang 
      Height          =   2295
      Left            =   2520
      TabIndex        =   54
      Top             =   -1680
      Visible         =   0   'False
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      HeadLines       =   2
      RowHeight       =   19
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
         AllowRowSizing  =   0   'False
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid dgAturanPakai 
      Height          =   2295
      Left            =   1080
      TabIndex        =   55
      Top             =   -1680
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      HeadLines       =   2
      RowHeight       =   19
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
         AllowRowSizing  =   0   'False
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dgDokter 
      Height          =   2295
      Left            =   0
      TabIndex        =   21
      Top             =   -1680
      Visible         =   0   'False
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      HeadLines       =   2
      RowHeight       =   19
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
         AllowRowSizing  =   0   'False
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdCetak 
      Caption         =   "&Cetak"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   0
      TabIndex        =   53
      Top             =   9240
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3495
      Left            =   0
      TabIndex        =   52
      Top             =   4680
      Width           =   18735
      Begin MSComctlLib.ListView lvDaftarBarang 
         Height          =   3135
         Left            =   120
         TabIndex        =   62
         Top             =   240
         Width           =   18495
         _ExtentX        =   32623
         _ExtentY        =   5530
         View            =   3
         Arrange         =   1
         LabelEdit       =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   8
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "No."
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Jenis Barang"
            Object.Width           =   3625
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Nama Barang"
            Object.Width           =   11114
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Jumlah"
            Object.Width           =   2778
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Aturan Pakai"
            Object.Width           =   4895
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Keterangan Pakai"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Keterangan"
            Object.Width           =   7858
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "kdJenisObat"
            Object.Width           =   0
         EndProperty
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Data Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   24
      Top             =   960
      Width           =   18735
      Begin VB.TextBox txtPenjamin 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   16200
         TabIndex        =   58
         Top             =   480
         Width           =   2415
      End
      Begin VB.TextBox txtRP 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   12960
         TabIndex        =   36
         Top             =   480
         Width           =   3135
      End
      Begin VB.TextBox txtNoPendaftaranOA 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1920
         MaxLength       =   15
         TabIndex        =   35
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtNoCMOA 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   360
         MaxLength       =   15
         TabIndex        =   34
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox txtNamaPasien 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   33
         Top             =   480
         Width           =   3135
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Umur"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   580
         Left            =   10440
         TabIndex        =   26
         Top             =   240
         Width           =   2415
         Begin VB.TextBox txtHr 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1680
            MaxLength       =   6
            TabIndex        =   29
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtBln 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   900
            MaxLength       =   6
            TabIndex        =   28
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtThn 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            MaxLength       =   6
            TabIndex        =   27
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "hr"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   2130
            TabIndex        =   32
            Top             =   270
            Width           =   165
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "bln"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   1350
            TabIndex        =   31
            Top             =   277
            Width           =   240
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "thn"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   550
            TabIndex        =   30
            Top             =   277
            Width           =   285
         End
      End
      Begin VB.TextBox txtSex 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9120
         TabIndex        =   25
         Top             =   480
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpTglMasuk 
         Height          =   330
         Left            =   6840
         TabIndex        =   60
         Top             =   480
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd/MM/yyyy HH:mm:ss"
         Format          =   159318019
         UpDown          =   -1  'True
         CurrentDate     =   37760
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tgl Masuk"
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
         Index           =   16
         Left            =   6840
         TabIndex        =   61
         Top             =   240
         Width           =   870
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Penjamin"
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
         Index           =   15
         Left            =   16200
         TabIndex        =   59
         Top             =   240
         Width           =   795
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ruangan Perawatan"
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
         Index           =   10
         Left            =   12960
         TabIndex        =   41
         Top             =   240
         Width           =   1725
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No. Pendaftaran"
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
         Index           =   6
         Left            =   1920
         TabIndex        =   40
         Top             =   240
         Width           =   1380
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No. RM"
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
         Index           =   7
         Left            =   360
         TabIndex        =   39
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nama Pasien"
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
         Index           =   2
         Left            =   3600
         TabIndex        =   38
         Top             =   240
         Width           =   1110
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Jenis Kelamin"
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
         Left            =   9120
         TabIndex        =   37
         Top             =   240
         Width           =   1155
      End
   End
   Begin VB.Frame frmDataResep 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Data Resep"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   22
      Top             =   2040
      Width           =   18735
      Begin VB.TextBox txtDokter 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   76
         Top             =   480
         Width           =   3015
      End
      Begin VB.TextBox txtDiagnosaDariPerawat 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   13800
         TabIndex        =   74
         Top             =   480
         Width           =   4455
      End
      Begin VB.TextBox txtDokterDPJP 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   4320
         TabIndex        =   64
         Top             =   480
         Width           =   3015
      End
      Begin MSComCtl2.DTPicker dtpTglResep 
         Height          =   330
         Left            =   240
         TabIndex        =   67
         Top             =   480
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd/MM/yyyy HH:mm:ss"
         Format          =   159318019
         UpDown          =   -1  'True
         CurrentDate     =   37760
      End
      Begin VB.TextBox txtNoOrder 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2520
         MaxLength       =   15
         TabIndex        =   65
         Top             =   480
         Width           =   1695
      End
      Begin VB.OptionButton chkpenjamin 
         Caption         =   "Penjamin"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1080
         TabIndex        =   43
         Top             =   960
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.OptionButton chkumum 
         Caption         =   "Umum"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2160
         TabIndex        =   42
         Top             =   960
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CheckBox chkDokterPemeriksa 
         Caption         =   "Dokter Penulis Resep/ Dokter Order"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   18720
         TabIndex        =   23
         Top             =   720
         Visible         =   0   'False
         Width           =   3255
      End
      Begin MSComCtl2.DTPicker dtpTglOrder 
         Height          =   330
         Left            =   240
         TabIndex        =   66
         Top             =   480
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd/MM/yyyy HH:mm:ss"
         Format          =   159383555
         UpDown          =   -1  'True
         CurrentDate     =   37760
      End
      Begin MSDataListLib.DataCombo dcRuanganTujuan 
         Height          =   330
         Left            =   10560
         TabIndex        =   68
         Top             =   480
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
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
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dokter Penulis Resep/ Dokter Order"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   17
         Left            =   7440
         TabIndex        =   77
         Top             =   240
         Width           =   2940
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Diagnosa "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   3
         Left            =   13800
         TabIndex        =   75
         Top             =   240
         Width           =   780
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No. Order"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   2520
         TabIndex        =   72
         Top             =   240
         Width           =   810
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tgl. Resep"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   1
         Left            =   240
         TabIndex        =   71
         Top             =   240
         Width           =   870
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ruangan Tujuan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   4
         Left            =   10560
         TabIndex        =   70
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dokter DPJP"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   8
         Left            =   4320
         TabIndex        =   69
         Top             =   240
         Width           =   1020
      End
   End
   Begin VB.Frame Frame8 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   0
      TabIndex        =   20
      Top             =   3000
      Width           =   18735
      Begin VB.TextBox txtkdKeteranganPakai 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   10920
         TabIndex        =   82
         Top             =   720
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.TextBox txtkdAturanPakai 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8040
         TabIndex        =   81
         Top             =   720
         Visible         =   0   'False
         Width           =   2775
      End
      Begin VB.TextBox txtKeteranganPakai 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   10920
         TabIndex        =   78
         Top             =   360
         Width           =   2655
      End
      Begin VB.TextBox txtKeterangan 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1050
         Left            =   13680
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   50
         Top             =   360
         Width           =   3615
      End
      Begin VB.CommandButton CmdDel 
         Caption         =   "&D"
         Height          =   255
         Left            =   16560
         TabIndex        =   73
         Top             =   360
         Width           =   255
      End
      Begin VB.TextBox txtAturanPakai 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8040
         TabIndex        =   48
         Top             =   360
         Width           =   2775
      End
      Begin VB.TextBox txtNamaBarang 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2400
         TabIndex        =   46
         Top             =   360
         Width           =   3855
      End
      Begin VB.TextBox txtJumlah 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6360
         TabIndex        =   45
         Top             =   360
         Width           =   1575
      End
      Begin MSDataListLib.DataCombo dcJenisObat 
         Height          =   330
         Left            =   240
         TabIndex        =   56
         Top             =   360
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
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
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&A"
         Height          =   255
         Left            =   16920
         TabIndex        =   63
         Top             =   360
         Width           =   255
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Keterangan Pakai"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   18
         Left            =   10920
         TabIndex        =   79
         Top             =   120
         Width           =   1410
      End
      Begin VB.Image imgDel 
         Height          =   480
         Left            =   18120
         Picture         =   "frmOrderEResepOA.frx":0CCA
         Top             =   240
         Width           =   480
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Jenis Barang"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   9
         Left            =   240
         TabIndex        =   57
         Top             =   120
         Width           =   1005
      End
      Begin VB.Image imgAdd 
         Height          =   480
         Left            =   17400
         Picture         =   "frmOrderEResepOA.frx":1278
         Top             =   240
         Width           =   480
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Keterangan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   14
         Left            =   13680
         TabIndex        =   51
         Top             =   120
         Width           =   945
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aturan Pakai"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   13
         Left            =   8040
         TabIndex        =   49
         Top             =   120
         Width           =   1020
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Jumlah"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   12
         Left            =   6360
         TabIndex        =   47
         Top             =   120
         Width           =   555
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nama Barang"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   11
         Left            =   2400
         TabIndex        =   44
         Top             =   120
         Width           =   1065
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   9240
      Width           =   18735
      Begin VB.TextBox txtTotalBiaya 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5640
         MaxLength       =   12
         TabIndex        =   11
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtPembebasan 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2880
         MaxLength       =   12
         TabIndex        =   10
         Text            =   "0"
         Top             =   1320
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.TextBox txtHarusDibayar 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   16200
         MaxLength       =   12
         TabIndex        =   9
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtJumlahBayar 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2880
         MaxLength       =   12
         TabIndex        =   8
         Text            =   "0"
         Top             =   1320
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.TextBox txtHutangPenjamin 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   10920
         MaxLength       =   12
         TabIndex        =   7
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtTanggunganRS 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   13560
         MaxLength       =   12
         TabIndex        =   6
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtTotalDiscount 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8280
         MaxLength       =   12
         TabIndex        =   5
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtTotPasienBayar 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3240
         TabIndex        =   4
         Text            =   "0"
         Top             =   480
         Visible         =   0   'False
         Width           =   2265
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Biaya"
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
         Index           =   5
         Left            =   5640
         TabIndex        =   19
         Top             =   240
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pembebasan"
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
         Index           =   20
         Left            =   3240
         TabIndex        =   18
         Top             =   1440
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Harus Dibayar"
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
         Index           =   21
         Left            =   16200
         TabIndex        =   17
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Jumlah Bayar"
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
         Index           =   22
         Left            =   3000
         TabIndex        =   16
         Top             =   1440
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Hutang Penjamin"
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
         Index           =   23
         Left            =   10920
         TabIndex        =   15
         Top             =   240
         Visible         =   0   'False
         Width           =   1950
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Tanggungan RS"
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
         Index           =   24
         Left            =   13560
         TabIndex        =   14
         Top             =   240
         Visible         =   0   'False
         Width           =   1860
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Discount"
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
         Index           =   25
         Left            =   8280
         TabIndex        =   13
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Total pasien Harus Bayar"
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
         Left            =   3240
         TabIndex        =   12
         Top             =   240
         Visible         =   0   'False
         Width           =   2145
      End
   End
   Begin VB.Frame Frame3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   0
      Top             =   8160
      Width           =   18735
      Begin VB.CommandButton cmdSimpan 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&Simpan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         MaskColor       =   &H00000040&
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   240
         Width           =   18495
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   16920
         TabIndex        =   2
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmOrderEResepOA.frx":189D
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   16920
      Picture         =   "frmOrderEResepOA.frx":425E
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmOrderEResepOA.frx":4FE6
      Stretch         =   -1  'True
      Top             =   0
      Width           =   17055
   End
   Begin VB.Menu mnuUbahData 
      Caption         =   "Ubah Data"
      Visible         =   0   'False
      Begin VB.Menu mnuUbahDataRacikan 
         Caption         =   "Ubah Data Racikan"
      End
   End
End
Attribute VB_Name = "frmOrderEresepOA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim TempMstrKdIsntalasi As String
Dim tempKdRuanganTujuan As String
Dim strFilterDokter As String
Dim i As Integer

Private Sub cmdAdd_Click()
Call imgAdd_Click
End Sub

Private Sub CmdDel_Click()
Call imgDel_Click
End Sub

Private Sub CmdSimpan_Click()
    If lvDaftarBarang.ListItems.Count = 0 Then Exit Sub
    With lvDaftarBarang
    If txtNoOrder.Text <> "" Then If sp_DeletedEresepPasien() = False Then Exit Sub
    If sp_Order() = False Then Exit Sub
        For i = 1 To lvDaftarBarang.ListItems.Count
            If sp_DetailOrderResepOA(txtNoOrder.Text, txtNoPendaftaranOA.Text, txtNoCMOA.Text, _
              Format(dtpTglResep.Value, "yyyy/MM/dd HH:mm:ss"), mstrKdRuangan, dcRuanganTujuan.BoundText, _
              .ListItems.Item(i).SubItems(7), .ListItems.Item(i).SubItems(2), .ListItems.Item(i).SubItems(3), txtDokter.Text, _
              .ListItems.Item(i).SubItems(4), .ListItems.Item(i).SubItems(5), .ListItems.Item(i).SubItems(6), .ListItems.Item(i).index) = False Then Exit Sub
        Next i
        
    strSQLz = "Delete PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & txtNoPendaftaranOA.Text & "' And KdRuangan='" & mstrKdRuangan & "'"
    Call msubRecFO(rsz, strSQLz)
    
    strSQLz = "Insert Into PeriksaDiagnosaOlehPerawat Values('" & txtNoPendaftaranOA & "','" & txtDiagnosaDariPerawat.Text & "','" & mstrKdRuangan & "','" & strIDPegawaiAktif & "' )"
    Call msubRecFO(rsz, strSQLz)
        
    'lvDaftarBarang.ListItems.Clear
    cmdSimpan.Enabled = False
    End With
End Sub

'Store procedure untuk menghapus orderan E-Resep pasien
Private Function sp_DeletedEresepPasien() As Boolean
    On Error GoTo hell
    sp_DeletedEresepPasien = True
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoOrder", adChar, adParamInput, 10, txtNoOrder.Text)
        .Parameters.Append .CreateParameter("idDeleted", adChar, adParamInput, 10, strIDPegawai)
        .Parameters.Append .CreateParameter("NamaPC", adVarChar, adParamInput, 100, Winsock1.LocalHostName)
        .Parameters.Append .CreateParameter("IPDeleted", adVarChar, adParamInput, 50, Winsock1.LocalIP)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Del_OrderResepOA"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam proses penyimpanan data", vbCritical, "Validasi"
            sp_DeletedEresepPasien = False
        Else
            'MsgBox "Delete Order E-Resep Berhasil", vbInformation, "Informasi"
            Call Add_HistoryLoginActivity("Del_OrderResepOA")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    Exit Function
hell:
    Call msubPesanError("Del_OrderResepOA")
    sp_DeletedEresepPasien = False
    Set dbcmd = Nothing
End Function

Private Sub dcJenisObat_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtNamaBarang.SetFocus
End Sub

Private Sub dgAturanPakai_Click()
    txtAturanPakai.Text = dgAturanPakai.Columns("SatuanEtiket").Value
    txtkdAturanPakai.Text = dgAturanPakai.Columns("kdSatuanEtiket").Value
    dgAturanPakai.Visible = False
    txtKeteranganPakai.SetFocus
End Sub

Private Sub dgAturanPakai_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyEscape) Then
        dgAturanPakai.Visible = False
        txtAturanPakai.SetFocus
    End If
End Sub

Private Sub dgAturanPakai_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call dgAturanPakai_Click
End Sub

Public Sub dgDokter_DblClick()
    Call dgDokter_KeyPress(13)
End Sub

Private Sub dgDokter_KeyPress(KeyAscii As Integer)
On Error Resume Next
If KeyAscii = 13 Then
    If intJmlDokter = 0 Then Exit Sub
    txtDokter.Text = dgDokter.Columns(1).Value
    dgDokter.Visible = False
    dcJenisObat.SetFocus
End If
If KeyAscii = 27 Then
    dgDokter.Visible = False
End If
End Sub

Private Sub dgKeteranganPakai_Click()
    txtkdKeteranganPakai.Text = dgKeteranganPakai.Columns("kdWaktuEtiket").Value
    txtKeteranganPakai.Text = dgKeteranganPakai.Columns("WaktuEtiket").Value
    dgKeteranganPakai.Visible = False
    txtKeterangan.SetFocus
    'txtKeterangan.Text = "TEST"
End Sub

Private Sub dgKeteranganPakai_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyEscape) Then
        dgKeteranganPakai.Visible = False
        txtKeteranganPakai.SetFocus
    End If
End Sub

Private Sub dgKeteranganPakai_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call dgKeteranganPakai_Click
End Sub

Private Sub dgNamaBarang_DblClick()
    Dim i As Integer
    Dim LV As ListItem
    txtNamaBarang.Text = dgNamaBarang.Columns("NamaBarang").Value
    
    For i = 1 To lvDaftarBarang.ListItems.Count
'    Set LV = lvDaftarBarang.ListItems.Add(, , i)
        If lvDaftarBarang.ListItems(i).SubItems(2) = txtNamaBarang.Text Then
            MsgBox "Barang tersebut sudah diinput", vbExclamation
            dgNamaBarang.Visible = False
            txtNamaBarang.Text = ""
            txtNamaBarang.SetFocus
            Exit Sub
        End If
    Next i
    
    dgNamaBarang.Visible = False
    'txtNamaBarang.SetFocus
    txtJumlah.SetFocus
End Sub

Private Sub dgNamaBarang_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyEscape) Then
        dgNamaBarang.Visible = False
        txtNamaBarang.SetFocus
    End If
End Sub

Private Sub dgNamaBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call dgNamaBarang_DblClick
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim strCtrlKey As String
    strCtrlKey = (Shift + vbCtrlMask)
    Select Case KeyCode
        Case vbKeyS
            If strCtrlKey = 4 Then
                Call imgAdd_Click
            End If
    End Select
End Sub

Private Sub Form_Load()
On Error GoTo errLoad
Dim curHargaBrg As Currency
Dim i, j As Integer
Dim tempSettingDataPendukung As Integer
Dim curHarusDibayar As Currency
'dcJenisObat.Visible = True

    If bolStatusTglPeriksaRealTime = True Then
        dtpTglOrder.Enabled = True
    Else
        dtpTglOrder.Enabled = False
    End If

'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    dtpTglOrder.Value = Now
    dtpTglResep.Value = Now

    strSQL11 = "SELECT Value FROM dbo.SettingGlobal WHERE Prefix='KdInstalasiApotek'"
    Call msubRecFO(rsC, strSQL11)
    TempMstrKdIsntalasi = IIf(rsC.EOF = True, "07", rsC(0))
    Call subLoadDcSource
    'Call DataBarang
     
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Public Sub DataBarang()
    strSQL = "Select kdJenisObat,JenisObat,NamaBarang,JumlahBarang,AturanPakai,Keterangan from V_DetailOrderEResepOAPasien Where NoOrder ='" & txtNoOrder.Text & "' and NoPendaftaran='" & txtNoPendaftaranOA.Text & "'"
    Call msubRecFO(rs, strSQL)
    With lvDaftarBarang
        .ListItems.Clear
        For i = 1 To rs.RecordCount
            .ListItems.Add , , i
            .ListItems(i).ListSubItems.Add , , IIf(IsNull(rs("JenisObat")) = True, "", rs("JenisObat").Value)
            .ListItems(i).ListSubItems.Add , , IIf(IsNull(rs("NamaBarang")) = True, "", rs("NamaBarang").Value)
            .ListItems(i).ListSubItems.Add , , IIf(IsNull(rs("JumlahBarang")) = True, "", rs("JumlahBarang").Value)
            .ListItems(i).ListSubItems.Add , , IIf(IsNull(rs("AturanPakai")) = True, "", rs("AturanPakai").Value)
            .ListItems(i).ListSubItems.Add , , IIf(IsNull(rs("Keterangan")) = True, "", rs("Keterangan").Value)
            .ListItems(i).ListSubItems.Add , , IIf(IsNull(rs("kdJenisObat")) = True, "", rs("kdJenisObat").Value)
            rs.MoveNext
        Next i
        cmdSimpan.Enabled = False
    End With
End Sub

Private Sub subLoadDcSource()
On Error GoTo errLoad
    Call msubDcSource(dcJenisObat, rs, "SELECT KdJenisObat, JenisObat FROM JenisObat where StatusEnabled=1 ORDER BY JenisObat")
    Call msubRecFO(rsE, "Select Value From SettingGlobal Where Prefix ='KdInstalasiApotek'")
    Call msubDcSource(dcRuanganTujuan, rs, "Select KdRuangan,NamaRuangan from Ruangan WHERE (Ruangan.StatusEnabled = 1) AND (Ruangan.KdInstalasi='07') And KdRuangan In ('702','703','704','709','710') order by KdRuangan")
    If InStr(1, mstrNamaRuangan, "Executive") <> 0 Then
        dcRuanganTujuan.BoundText = "709"
        tempKdRuanganTujuan = "709"
    Else
        dcRuanganTujuan.BoundText = "702"
        tempKdRuanganTujuan = "702"
    End If
    
    strSQL5 = "Select Diagnosa From PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & txtNoPendaftaranOA.Text & "'"
    Call msubRecFO(rs5, strSQL5)
    If rs5.RecordCount > 0 Then
        txtDiagnosaDariPerawat.Text = rs5("Diagnosa")
    End If

Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Function sp_Order() As Boolean
On Error GoTo errLoad

    sp_Order = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoOrder", adChar, adParamInput, 10, IIf(txtNoOrder.Text = "", Null, txtNoOrder.Text))
        .Parameters.Append .CreateParameter("TglOrder", adDate, adParamInput, , Format(dtpTglOrder.Value, "yyyy/MM/dd"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, IIf(mstrKdRuangan = "", Null, mstrKdRuangan))
        .Parameters.Append .CreateParameter("KdRuanganTujuan", adChar, adParamInput, 3, IIf(dcRuanganTujuan.BoundText = "", Null, dcRuanganTujuan.BoundText))
        .Parameters.Append .CreateParameter("KdSupplier", adChar, adParamInput, 4, Null)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("TglJatuhTempo", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("OutKode", adChar, adParamOutput, 10, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_StrukOrder"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value") <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data", vbCritical, "Validasi"
            sp_Order = False
        Else
            txtNoOrder.Text = .Parameters("OutKode")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With

Exit Function
errLoad:
    Call msubPesanError
    sp_Order = False
End Function

Private Sub Form_Unload(Cancel As Integer)
If blnEresep = True Then
    frmDaftarPasienRJ.DaftarOrderEresep
    blnEresep = False
End If
    Call frmDaftarPasienRJ.DaftarOrderEresep
    Call frmDaftarPasienRJ.cmdCari_Click
End Sub

Private Sub imgAdd_Click()
On Error GoTo errLoad
    If funcCekValidasi = False Then Exit Sub
    
    
    Dim LV As ListItem
    Dim i As String
        With lvDaftarBarang
            i = .ListItems.Count + 1
            Set LV = .ListItems.Add(, , i)
            LV.SubItems(1) = dcJenisObat.Text
            LV.SubItems(2) = txtNamaBarang.Text
            LV.SubItems(3) = txtJumlah.Text
            LV.SubItems(4) = txtAturanPakai.Text
            LV.SubItems(5) = txtKeteranganPakai.Text
            LV.SubItems(6) = txtKeterangan.Text
            LV.SubItems(7) = dcJenisObat.BoundText
        End With
    Call ClearData
    dcJenisObat.SetFocus
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub imgDel_Click()
    If lvDaftarBarang.ListItems.Count = 0 Then Exit Sub
    lvDaftarBarang.ListItems.Remove (lvDaftarBarang.selectedItem.index)
End Sub

Private Sub lvDaftarBarang_KeyDown(KeyCode As Integer, Shift As Integer)
If lvDaftarBarang.ListItems.Count = 0 Then Exit Sub
    Dim strCtrlKey As String
    strCtrlKey = (Shift + vbCtrlMask)
    Select Case KeyCode
        Case vbKeyDelete
            Call imgDel_Click
    End Select
End Sub

Private Function funcCekValidasi() As Boolean
    If dcJenisObat.Text = "" Then
        MsgBox "Jenis obat harus diisi", vbExclamation, "Validasi"
        funcCekValidasi = False
        dcJenisObat.SetFocus
        Exit Function
    End If
    If txtNamaBarang.Text = "" Then
        MsgBox "Nama barang tidak boleh kosong", vbExclamation, "Validasi"
        funcCekValidasi = False
        txtNamaBarang.SetFocus
        Exit Function
    End If
    If txtJumlah.Text = "" Then
        MsgBox "Jumlah barang tidak boleh kosong", vbExclamation, "Validasi"
        funcCekValidasi = False
        txtJumlah.SetFocus
        Exit Function
    End If
        If dbRst.EOF = True Then
        MsgBox "Barang tersebut belum ada di master barang, silahkan hubungi administrator", vbExclamation, "Validasi"
        funcCekValidasi = False
        txtNamaBarang.SetFocus
        Exit Function
    End If
    funcCekValidasi = True
End Function

Private Sub lvDaftarBarang_KeyPress(KeyAscii As Integer)
MsgBox KeyAscii
End Sub

Private Sub txtAturanPakai_Change()
    If Len(txtAturanPakai.Text) > 0 Then
        With dgAturanPakai
            
            strSQL = "select kdSatuanEtiket,SatuanEtiket from SatuanEtiketResep where SatuanEtiket like '%" & txtAturanPakai.Text & "%' Order By SatuanEtiket"
            Call msubRecFO(dbrs, strSQL)
            Set .DataSource = dbrs
            For i = 0 To .Columns.Count - 1
                .Columns(i).Width = 0
            Next i
            .Columns("kdSatuanEtiket").Width = 500
            .Columns("SatuanEtiket").Width = 2775
            .Top = txtAturanPakai.Top + txtAturanPakai.Height + Frame8.Top
            .Left = 8040
            .Visible = True
        End With
    Else
        dgAturanPakai.Visible = False
    End If
End Sub

Private Sub txtAturanPakai_KeyDown(KeyCode As Integer, Shift As Integer)
If Len(txtAturanPakai.Text) > 0 Then
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
        If dgAturanPakai.Visible = False Then dgAturanPakai.Visible = True
        dgAturanPakai.SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        dgAturanPakai.Visible = False
    End If
End If
End Sub

Private Sub txtAturanPakai_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then Call dgAturanPakai_Click
End Sub

Private Sub txtDokter_Change()
    If Len(txtDokter.Text) > 0 Then
        With dgDokter
            .Top = txtDokter.Top + txtDokter.Height + frmDataResep.Top
            .Left = 7440
            .Visible = True
            strFilterDokter = "WHERE NamaDokter like '%" & txtDokter.Text & "%'"
            'mstrKdDokter = ""
            Call subLoadDokter
        End With
    Else
        dgDokter.Visible = False
    End If
End Sub

'untuk meload data dokter di grid
Private Sub subLoadDokter()
    On Error GoTo hell
    strSQL = "SELECT KodeDokter AS [Kode Dokter],NamaDokter AS [Nama Dokter],JK,Jabatan FROM V_DaftarDokter " & strFilterDokter
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    intJmlDokter = rs.RecordCount
    Set dgDokter.DataSource = rs
    With dgDokter
        .Columns(0).Width = 1200
        .Columns(1).Width = 4000
        .Columns(2).Width = 400
        .Columns(3).Width = 3000
    End With
    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub txtDokter_DblClick()
    Call dgDokter_KeyPress(13)
End Sub

Private Sub txtDokter_KeyPress(KeyAscii As Integer)
'On Error GoTo hell
    If KeyAscii = 13 Then
        If intJmlDokter = 0 Then Exit Sub
    End If
    If KeyAscii = 27 Then
        dgDokter.Visible = False
    End If
'hell:
End Sub

Private Sub txtJumlah_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then txtAturanPakai.SetFocus
End Sub

Private Sub txtKeterangan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAdd.SetFocus
End Sub

Private Sub txtKeteranganPakai_Change()
    If Len(txtKeteranganPakai.Text) > 0 Then
        With dgKeteranganPakai
            
            strSQL = "Select kdWaktuEtiket, WaktuEtiket from WaktuEtiketResep where WaktuEtiket like '%" & txtKeteranganPakai.Text & "%' Order By kdWaktuEtiket"
            Call msubRecFO(dbrz, strSQL)
            Set .DataSource = dbrz
            For i = 0 To .Columns.Count - 1
                .Columns(i).Width = 0
            Next i
            .Columns("kdWaktuEtiket").Width = 500
            .Columns("WaktuEtiket").Width = 2775
            .Top = txtKeteranganPakai.Top + txtKeteranganPakai.Height + Frame8.Top
            .Left = 10920
            .Visible = True
        End With
    Else
        dgKeteranganPakai.Visible = False
    End If
End Sub

Private Sub txtKeteranganPakai_KeyDown(KeyCode As Integer, Shift As Integer)
If Len(txtKeteranganPakai.Text) > 0 Then
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
        If dgKeteranganPakai.Visible = False Then dgKeteranganPakai.Visible = True
        dgKeteranganPakai.SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        dgKeteranganPakai.Visible = False
    End If
End If
End Sub

Private Sub txtNamaBarang_Change()
    If Len(txtNamaBarang.Text) > 0 Then
        With dgNamaBarang
            strSQL = "Select Distinct NamaBarang from MasterBarang where StatusEnabled=1 and NamaBarang like '%" & txtNamaBarang.Text & "%'"
            Call msubRecFO(dbRst, strSQL)
            Set .DataSource = dbRst
            For i = 0 To .Columns.Count - 1
                .Columns(i).Width = 0
            Next i
            .Columns("NamaBarang").Width = 6255
            .Top = txtNamaBarang.Top + txtNamaBarang.Height + Frame8.Top
            .Left = 2400
            .Visible = True
        If dbRst.EOF = True Then .Visible = False
        End With
    Else
        dgNamaBarang.Visible = False
    End If
End Sub

Private Sub txtNamaBarang_KeyDown(KeyCode As Integer, Shift As Integer)
If Len(txtNamaBarang.Text) > 0 Then
    If KeyCode = vbKeyDown Or KeyCode = vbKeyUp Then
        If dbRst.EOF = True Then dgNamaBarang.Visible = False: Exit Sub
        If dgNamaBarang.Visible = False Then dgNamaBarang.Visible = True
        dgNamaBarang.SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        dgNamaBarang.Visible = False
    End If
End If
End Sub

Sub ClearData()
    dcJenisObat.Text = ""
    txtNamaBarang.Text = ""
    txtJumlah.Text = ""
    txtAturanPakai.Text = ""
    txtKeterangan.Text = ""
End Sub

Private Function sp_DetailOrderResepOA(f_noOrder As String, f_NoPendaftaran As String, f_noCM As String, f_tglResep As Date, f_KdRuangan As String, f_kdRuanganTujuan As String, f_KdJenisObat As String, f_NamaBarang As String, f_JumlahBarang As String, f_NamaDokter As String, f_AturanPakai As String, f_KeteranganPakai As String, f_Keterangan As String, f_ResepKe As String) As Boolean
On Error GoTo errLoad

    sp_DetailOrderResepOA = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoOrder", adChar, adParamInput, 10, f_noOrder)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, f_NoPendaftaran)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, f_noCM)
        .Parameters.Append .CreateParameter("TglResep", adDate, adParamInput, , Format(f_tglResep, "yyyy/MM/dd hh:mm:ss"))
        .Parameters.Append .CreateParameter("kdRuangan", adVarChar, adParamInput, 3, f_KdRuangan)
        .Parameters.Append .CreateParameter("kdRuanganTujuan", adVarChar, adParamInput, 3, f_kdRuanganTujuan)
        .Parameters.Append .CreateParameter("kdJenisObat", adVarChar, adParamInput, 2, f_KdJenisObat)
        .Parameters.Append .CreateParameter("NamaBarang", adVarChar, adParamInput, 100, f_NamaBarang)
        .Parameters.Append .CreateParameter("JmlBarang", adDouble, adParamInput, , CDbl(f_JumlahBarang))
        .Parameters.Append .CreateParameter("NamaDokter", adVarChar, adParamInput, 100, f_NamaDokter)
        .Parameters.Append .CreateParameter("AturanPakai", adVarChar, adParamInput, 100, f_AturanPakai)
        .Parameters.Append .CreateParameter("KeteranganPakai", adVarChar, adParamInput, 100, f_KeteranganPakai)
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 1000, IIf(f_Keterangan = "", Null, f_Keterangan))
        .Parameters.Append .CreateParameter("ResepKe", adTinyInt, adParamInput, , f_ResepKe)
        

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_DetailOrderResepOA"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value") <> 0 Then
            MsgBox "Ada kesalahan dalam proses penyimpanan data", vbCritical, "Validasi"
            sp_DetailOrderResepOA = False

        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With

Exit Function
errLoad:
    Call msubPesanError
    sp_DetailOrderResepOA = False
'    Resume 0
End Function
