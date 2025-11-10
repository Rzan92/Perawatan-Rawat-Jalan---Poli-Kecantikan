VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmPeriksaDiagnosaV2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Periksa Diagnosa"
   ClientHeight    =   8025
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10155
   Icon            =   "frmPeriksaDiagnosaV2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   10155
   Begin VB.CommandButton cmdTutup 
      Caption         =   "&Tutup"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8400
      TabIndex        =   24
      Top             =   7560
      Width           =   1575
   End
   Begin VB.CommandButton cmdHapusDiagnosa 
      Caption         =   "&Hapus"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6840
      TabIndex        =   23
      Top             =   7560
      Width           =   1575
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   7080
      Top             =   840
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6255
      Left            =   105
      TabIndex        =   0
      Top             =   1200
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   11033
      _Version        =   393216
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Diagnosa Dari Perawat"
      TabPicture(0)   =   "frmPeriksaDiagnosaV2.frx":0CCA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "ICD 10"
      TabPicture(1)   =   "frmPeriksaDiagnosaV2.frx":0CE6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "fraDaftarDiagnosa"
      Tab(1).Control(1)=   "Frame2"
      Tab(1).Control(2)=   "Timer2"
      Tab(1).Control(3)=   "txtCariDiagnosa"
      Tab(1).Control(4)=   "dgDaftarPeriksaDiagnosa"
      Tab(1).Control(5)=   "dcRuangan"
      Tab(1).Control(6)=   "dcJenisDiagnosa"
      Tab(1).Control(7)=   "dtpTglPeriksa"
      Tab(1).Control(8)=   "dcDokterPemberiDiagnosa"
      Tab(1).Control(9)=   "Label10"
      Tab(1).Control(10)=   "Label9"
      Tab(1).Control(11)=   "Label4"
      Tab(1).Control(12)=   "Label3"
      Tab(1).Control(13)=   "Label2"
      Tab(1).Control(14)=   "Label1"
      Tab(1).ControlCount=   15
      TabCaption(2)   =   "ICD 9"
      TabPicture(2)   =   "frmPeriksaDiagnosaV2.frx":0D02
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Timer3"
      Tab(2).Control(1)=   "fraDaftarDiagnosaTindakan"
      Tab(2).Control(2)=   "txtCariDiagnosaTindakan"
      Tab(2).Control(3)=   "dcJenisDiagnosaTindakan"
      Tab(2).Control(4)=   "dgDaftarPeriksaDiagnosaTindakan"
      Tab(2).Control(5)=   "dcICD10"
      Tab(2).Control(6)=   "Label7"
      Tab(2).Control(7)=   "Label6"
      Tab(2).Control(8)=   "Label5"
      Tab(2).ControlCount=   9
      TabCaption(3)   =   "Riwayat Pelayanan"
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "dgRiwayatPelayanan"
      Tab(3).ControlCount=   1
      Begin VB.Frame fraDaftarDiagnosa 
         Height          =   2295
         Left            =   -73320
         TabIndex        =   12
         Top             =   2880
         Visible         =   0   'False
         Width           =   8055
         Begin MSDataGridLib.DataGrid dgDaftarDiagnosa 
            Height          =   1935
            Left            =   120
            TabIndex        =   13
            Top             =   240
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   3413
            _Version        =   393216
            AllowUpdate     =   -1  'True
            Appearance      =   0
            HeadLines       =   2
            RowHeight       =   19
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
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   -68040
         TabIndex        =   25
         Top             =   960
         Width           =   2775
         Begin VB.TextBox txtBeratBadan 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1440
            TabIndex        =   26
            Text            =   "0"
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label8 
            Caption         =   "Berat Badan"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   27
            Top             =   360
            Width           =   1215
         End
      End
      Begin VB.Timer Timer3 
         Enabled         =   0   'False
         Interval        =   1
         Left            =   -66720
         Top             =   480
      End
      Begin VB.Frame fraDaftarDiagnosaTindakan 
         Height          =   2295
         Left            =   -72720
         TabIndex        =   19
         Top             =   1920
         Visible         =   0   'False
         Width           =   7455
         Begin MSDataGridLib.DataGrid dgDaftarDiagnosaTindakan 
            Height          =   1935
            Left            =   120
            TabIndex        =   20
            Top             =   240
            Width           =   7215
            _ExtentX        =   12726
            _ExtentY        =   3413
            _Version        =   393216
            AllowUpdate     =   -1  'True
            Appearance      =   0
            HeadLines       =   2
            RowHeight       =   19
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
      Begin VB.TextBox txtCariDiagnosaTindakan 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   -72720
         TabIndex        =   17
         Top             =   1560
         Width           =   4935
      End
      Begin VB.Timer Timer2 
         Enabled         =   0   'False
         Interval        =   1
         Left            =   -67920
         Top             =   2880
      End
      Begin VB.TextBox txtCariDiagnosa 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   -73320
         TabIndex        =   7
         Top             =   2520
         Width           =   4935
      End
      Begin VB.Frame Frame1 
         Caption         =   "Diagnosa dari perawat"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5535
         Left            =   120
         TabIndex        =   1
         Top             =   480
         Width           =   9720
         Begin VB.CommandButton cmdHapusDiagnosaDariPerawat 
            Caption         =   "Hapus"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   6360
            TabIndex        =   35
            Top             =   2280
            Width           =   1575
         End
         Begin VB.CommandButton cmdSimpanDiagnosaDariPerawat 
            Caption         =   "Simpan"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   8040
            TabIndex        =   34
            Top             =   2280
            Width           =   1575
         End
         Begin VB.TextBox txtDiagnosaDariPerawat 
            Appearance      =   0  'Flat
            Height          =   1455
            Left            =   120
            MultiLine       =   -1  'True
            TabIndex        =   2
            Top             =   720
            Width           =   9495
         End
         Begin MSDataGridLib.DataGrid dgDiagnosaDariPerawat 
            Height          =   2655
            Left            =   120
            TabIndex        =   31
            Top             =   2760
            Width           =   9495
            _ExtentX        =   16748
            _ExtentY        =   4683
            _Version        =   393216
            AllowUpdate     =   -1  'True
            Appearance      =   0
            HeadLines       =   2
            RowHeight       =   19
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
         Begin MSDataListLib.DataCombo dcRuanganPerawat 
            Height          =   315
            Left            =   960
            TabIndex        =   32
            Top             =   360
            Width           =   4935
            _ExtentX        =   8705
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin VB.Label Label11 
            Caption         =   "Ruangan"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   33
            Top             =   360
            Width           =   855
         End
      End
      Begin MSDataGridLib.DataGrid dgDaftarPeriksaDiagnosa 
         Height          =   2895
         Left            =   -74880
         TabIndex        =   5
         Top             =   3240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   5106
         _Version        =   393216
         AllowUpdate     =   -1  'True
         Appearance      =   0
         HeadLines       =   2
         RowHeight       =   19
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
      Begin MSDataListLib.DataCombo dcRuangan 
         Height          =   315
         Left            =   -73320
         TabIndex        =   8
         Top             =   1080
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcJenisDiagnosa 
         Height          =   315
         Left            =   -73320
         TabIndex        =   9
         Top             =   2040
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker dtpTglPeriksa 
         Height          =   330
         Left            =   -73320
         TabIndex        =   11
         Top             =   600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   157679619
         UpDown          =   -1  'True
         CurrentDate     =   38077
      End
      Begin MSDataListLib.DataCombo dcJenisDiagnosaTindakan 
         Height          =   315
         Left            =   -72720
         TabIndex        =   16
         Top             =   1200
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid dgDaftarPeriksaDiagnosaTindakan 
         Height          =   3255
         Left            =   -74880
         TabIndex        =   21
         Top             =   2880
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   5741
         _Version        =   393216
         AllowUpdate     =   -1  'True
         Appearance      =   0
         HeadLines       =   2
         RowHeight       =   19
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
      Begin MSDataListLib.DataCombo dcICD10 
         Height          =   315
         Left            =   -72720
         TabIndex        =   22
         Top             =   840
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcDokterPemberiDiagnosa 
         Height          =   315
         Left            =   -73320
         TabIndex        =   29
         Top             =   1560
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid dgRiwayatPelayanan 
         Height          =   5775
         Left            =   -74880
         TabIndex        =   36
         Top             =   360
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   10186
         _Version        =   393216
         AllowUpdate     =   -1  'True
         Appearance      =   0
         HeadLines       =   2
         RowHeight       =   19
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
      Begin VB.Label Label10 
         Caption         =   "Ruangan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   30
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label9 
         Caption         =   "Dokter"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   28
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Label Label7 
         Caption         =   "Diagnosa Tindakan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74760
         TabIndex        =   18
         Top             =   1560
         Width           =   1935
      End
      Begin VB.Label Label6 
         Caption         =   "Jenis Diagnosa Tindakan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74760
         TabIndex        =   15
         Top             =   1200
         Width           =   2055
      End
      Begin VB.Label Label5 
         Caption         =   "ICD 10"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74760
         TabIndex        =   14
         Top             =   840
         Width           =   2055
      End
      Begin VB.Label Label4 
         Caption         =   "Tgl Periksa"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   10
         Top             =   600
         Width           =   2055
      End
      Begin VB.Label Label3 
         Caption         =   "Diagnosa"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   6
         Top             =   2520
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Jenis Diagnosa"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   4
         Top             =   2040
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Ruangan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   3
         Top             =   4080
         Width           =   2055
      End
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   8280
      Picture         =   "frmPeriksaDiagnosaV2.frx":0D1E
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmPeriksaDiagnosaV2.frx":1AA6
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmPeriksaDiagnosaV2.frx":4467
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7455
   End
End
Attribute VB_Name = "frmPeriksaDiagnosaV2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public strLokalNoPendaftaran As String
Public strLokalNoCM As String
Public strLokalKdSubInstalasi As String
Public strLokalKdRuanganTerakhir As String
Public strLokalIdDokterPemeriksa As String
Dim boolMatikanEventChange As Boolean
Public strLokalNamaFormPengirim As String
Public strLokalNamaInstalasiTerakhir As String
Public strLokalNamaRuanganTerakhir As String


Private Sub cmdHapusDiagnosa_Click()
On Error GoTo duaTambahDuaSamaDenganLima

    If SSTab1.Tab = 1 Then
        Call sp_DelDiagnosa(dbcmd, dgDaftarPeriksaDiagnosa.Columns("KdDiagnosa"))
        Call loadDataPeriksaDiagnosa
    ElseIf SSTab1.Tab = 2 Then
        Call sp_AUDDetailPeriksaDiagnosa(dbcmd, dgDaftarPeriksaDiagnosaTindakan.Columns("KodeICD10"), dgDaftarPeriksaDiagnosaTindakan.Columns("KdDiagnosaTindakan"), "D")
        Call loadDataPeriksaDiagnosaTindakan
    End If
    
    
    MsgBox "Hapus diagnosa berhasil", vbInformation
    
    Exit Sub
    
duaTambahDuaSamaDenganLima:
Call msubPesanError
End Sub

Private Sub cmdHapusDiagnosaDariPerawat_Click()
On Error GoTo duaTambahDuaSamaDenganLima
    
    strSQLz = "Delete PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dgDiagnosaDariPerawat.Columns("KdRuangan") & "'"
    Call msubRecFO(rsz, strSQLz)
    
    
    MsgBox "Hapus berhasil", vbInformation
    
    txtDiagnosaDariPerawat.Text = ""
    Call loadDataPeriksaDiagnosaDariPerawat
    
   Exit Sub
duaTambahDuaSamaDenganLima:
    msubPesanError
End Sub

Private Sub cmdSimpanDiagnosaDariPerawat_Click()
    On Error GoTo duaTambahDuaSamaDenganLima
    
    If dcRuanganPerawat.MatchedWithList = False Then Exit Sub
    
    strSQLz = "Delete PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dcRuangan.BoundText & "'"
    Call msubRecFO(rsz, strSQLz)
    
    strSQLz = "Insert Into PeriksaDiagnosaOlehPerawat Values('" & strLokalNoPendaftaran & "','" & txtDiagnosaDariPerawat.Text & "','" & dcRuanganPerawat.BoundText & "','" & strIDPegawaiAktif & "' )"
    Call msubRecFO(rsz, strSQLz)
    
    MsgBox "Simpan berhasil", vbInformation
    
    txtDiagnosaDariPerawat.Text = ""
    Call loadDataPeriksaDiagnosaDariPerawat
    
   Exit Sub
duaTambahDuaSamaDenganLima:
    msubPesanError
End Sub


Private Sub cmdTutup_Click()
    Unload Me
    strLokalNamaFormPengirim = ""
End Sub

Private Sub dcDokterPemberiDiagnosa_Click(Area As Integer)
        Call msubDcSource(dcDokterPemberiDiagnosa, rsz, "Select KodeDokter,NamaDokter From V_DaftarDokter")
End Sub

Private Sub dcDokterPemberiDiagnosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dcJenisDiagnosa.SetFocus
    End If
End Sub

Private Sub dcICD10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dcJenisDiagnosaTindakan.SetFocus
    End If
End Sub

Private Sub dcJenisDiagnosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCariDiagnosa.SetFocus
    End If
End Sub

Private Sub dcJenisDiagnosaTindakan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCariDiagnosaTindakan.SetFocus
    End If
End Sub

Private Sub dcRuangan_Click(Area As Integer)
        Call msubDcSource(dcRuangan, rsz, "Select KdRuangan,NamaRuangan From V_RiwayatKelasPelayananDanRuanganPasien Where NoPendaftaran='" & strLokalNoPendaftaran & "'")
End Sub

Private Sub dcRuangan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dcDokterPemberiDiagnosa.SetFocus
    End If
End Sub

Private Sub dcRuanganPerawat_Change()
    strSQLx = "Select Diagnosa From PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dcRuanganPerawat.BoundText & "'"
    Call msubRecFO(rsx, strSQLx)
    If rsx.RecordCount > 0 Then
        txtDiagnosaDariPerawat.Text = rsx("Diagnosa")
    Else
        txtDiagnosaDariPerawat.Text = ""
    End If
    
End Sub


Private Sub dgDaftarDiagnosa_DblClick()
    On Error GoTo duaTambahDuaSamaDenganLima
    
    If cekVariabelLokalKosong <> "" Then Exit Sub
    
    If dcJenisDiagnosa.Text = "" Then
        MsgBox "Jenis diagnosa harus diisi", vbCritical
        dcJenisDiagnosa.SetFocus
        Exit Sub
    End If
    
    sTRSQLE = "Select [Nama Lengkap] From v_CariPasien_2 Where NoCM='" & strLokalNoCM & "' And [Nama Lengkap] Like '%Ny.Bayi%' "
    Call msubRecFO(rsE, sTRSQLE)
    If rsE.RecordCount > 0 Then
        If txtBeratBadan < 1 Then
            MsgBox "Tolong isi berat badan dengan benar!", vbCritical
            Exit Sub
        End If
    End If
    
    If dcRuangan.Text = "" Then
        MsgBox "Tolong isi ruangannya!", vbCritical
        Exit Sub
    End If
    
    If dcDokterPemberiDiagnosa.Text = "" Then
        MsgBox "Tolong isi dokter pemberi diagnosanya!", vbCritical
        Exit Sub
    End If
    
    sTRSQLE = "Select KdDiagnosa From PeriksaDiagnosa Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdDiagnosa='" & dgDaftarDiagnosa.Columns("KdDiagnosa") & "'"
    Call msubRecFO(rsE, sTRSQLE)
    If rsE.RecordCount > 0 Then
        MsgBox "Daignosa sudah ada", vbInformation
        Exit Sub
    End If
    
    If dcJenisDiagnosa.BoundText = "05" Then
        sTRSQLE = "Select KdDiagnosa From PeriksaDiagnosa Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdJenisDiagnosa='05'"
        Call msubRecFO(rsE, sTRSQLE)
        If rsE.RecordCount > 0 Then
            MsgBox "Diagnosa utama sudah ada", vbInformation
            Exit Sub
        End If
    End If
    
    If sp_PeriksaDiagnosa(dbcmd, dgDaftarDiagnosa.Columns("KdDiagnosa")) = False Then Exit Sub
    
    strSQL5 = "Delete PeriksaDiagnosaBeratBadan Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
    Call msubRecFO(rsE, strSQL5)
    
    strSQL5 = "Insert Into PeriksaDiagnosaBeratBadan Values('" & strLokalNoPendaftaran & "','" & Trim(txtBeratBadan.Text) & "')"
    Call msubRecFO(rsE, strSQL5)
    
    MsgBox "Simpan data periksa diagnosa berhasil", vbInformation
    
'    dgDaftarDiagnosa.Visible = False
    fraDaftarDiagnosa.Visible = False
    Call loadDataPeriksaDiagnosa
    
    boolMatikanEventChange = True
    txtCariDiagnosa.Text = ""
    Timer2.Enabled = True
    boolMatikanEventChange = False
    
    
Exit Sub
duaTambahDuaSamaDenganLima:
    Call msubPesanError
End Sub

Private Sub dgDaftarDiagnosa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        fraDaftarDiagnosa.Visible = False
    End If
End Sub

Private Sub dgDaftarDiagnosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call dgDaftarDiagnosa_DblClick
    End If
End Sub

Private Sub dgDaftarDiagnosaTindakan_DblClick()
    On Error GoTo duaTambahDuaSamaDenganLima
    
    If dcJenisDiagnosaTindakan.Text = "" Then
        MsgBox "Jenis diagnosa harus diisi", vbCritical
        dcJenisDiagnosaTindakan.SetFocus
        Exit Sub
    End If
    
    sTRSQLE = "Select KdDiagnosa From DetailPeriksaDiagnosa Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdDiagnosaTindakan='" & dgDaftarDiagnosaTindakan.Columns("KdDiagnosaTindakan") & "'"
    Call msubRecFO(rsE, sTRSQLE)
    If rsE.RecordCount > 0 Then
        MsgBox "Diagnosa tindakan sudah ada", vbInformation
        Exit Sub
    End If
        
'    If sp_PeriksaDiagnosa(dbcmd, dgDaftarDiagnosa.Columns("KdDiagnosa")) = False Then Exit Sub
    If sp_AUDDetailPeriksaDiagnosa(dbcmd, dcICD10.BoundText, dgDaftarDiagnosaTindakan.Columns("KdDiagnosaTindakan"), "A") = False Then Exit Sub
    MsgBox "Simpan data periksa diagnosa berhasil", vbInformation
    
'    dgDaftarDiagnosa.Visible = False
    fraDaftarDiagnosaTindakan.Visible = False
    Call loadDataPeriksaDiagnosaTindakan
    
    boolMatikanEventChange = True
    txtCariDiagnosaTindakan.Text = ""
'    Timer2.Enabled = True
    boolMatikanEventChange = False
    
Exit Sub
duaTambahDuaSamaDenganLima:
    Call msubPesanError
End Sub

Private Sub dgDaftarDiagnosaTindakan_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        fraDaftarDiagnosaTindakan.Visible = False
    End If
End Sub

Private Sub dgDaftarDiagnosaTindakan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call dgDaftarDiagnosaTindakan_DblClick
    End If
End Sub

Private Sub dgDiagnosaDariPerawat_Click()
    strSQLx = "Select Diagnosa From PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dgDiagnosaDariPerawat.Columns("KdRuangan") & "'"
    Call msubRecFO(rsx, strSQLx)
    If rsx.RecordCount > 0 Then
        txtDiagnosaDariPerawat.Text = rsx("Diagnosa")
    Else
        txtDiagnosaDariPerawat.Text = ""
    End If
End Sub

Private Sub dgRiwayatPelayanan_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgRiwayatPelayanan
    WheelHook.WheelHook dgRiwayatPelayanan
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = vbKeyEscape Then
'        dgDaftarDiagnosa.Visible = False
'    End If
End Sub

Private Sub Form_Load()
    On Error GoTo duaTambahDuaSamaDenganLima
    
    Call centerForm(Me, MDIUtama)
    dtpTglPeriksa.Value = Now
    SSTab1.Tab = 0
    Call msubDcSource(dcJenisDiagnosa, rsz, "Select KdJenisDiagnosa,JenisDiagnosa From JenisDiagnosa Where NamaExternal <> 'DiagnosaTindakan' And StatusEnabled='1'")
    Call msubDcSource(dcJenisDiagnosaTindakan, rsz, "Select KdJenisDiagnosa,JenisDiagnosa From JenisDiagnosa Where NamaExternal ='DiagnosaTindakan' And StatusEnabled='1'")
    Call msubDcSource(dcDokterPemberiDiagnosa, rsz, "Select KodeDokter,NamaDokter From V_DaftarDokter")

    Call inisialisasiVariabelLokal
    Call loadDataPeriksaDiagnosa
    Call loadDataPeriksaDiagnosaTindakan
    Call loadDataPeriksaDiagnosaDariPerawat
    Call subLoadPelayananYangDidapat
    
    Call msubDcSource(dcICD10, rs5, "Select KdDiagnosa, KdDiagnosaDanJenisDiagnosa From V_PeriksaDiagnosaPasien Where NoPendaftaran='" & strLokalNoPendaftaran & "'")
'    Call msubDcSource(dcRuangan, rsz, "Select KdRuangan,NamaRuangan From V_RiwayatKelasPelayananDanRuanganPasien Where NoPendaftaran='" & strLokalNoPendaftaran & "'")
    Call msubDcSource(dcRuanganPerawat, rsz, "Select KdRuangan,NamaRuangan From V_RiwayatKelasPelayananDanRuanganPasien Where NoPendaftaran='" & strLokalNoPendaftaran & "'")
    dcRuanganPerawat.Text = strLokalNamaRuanganTerakhir
    dcRuanganPerawat.BoundText = strLokalKdRuanganTerakhir
    
    Timer1.Enabled = True
    
    strSQL5 = "Select Diagnosa From PeriksaDiagnosaOlehPerawat Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
    Call msubRecFO(rs5, strSQL5)
    If rs5.RecordCount > 0 Then
        txtDiagnosaDariPerawat.Text = rs5("Diagnosa")
    End If
    
    Dim posisiGarisMiring As Integer
    strSQL5 = "Select TinggiBeratBadan From DetailHasilTindakanMedisBersalin Where NoCmBayi='" & strLokalNoCM & "'"
    Call msubRecFO(rs5, strSQL5)
    If rs5.RecordCount > 0 Then
        If IsNull(rs5("TinggiBeratBadan")) = False Then
            posisiGarisMiring = InStr(1, rs5("TinggiBeratBadan"), "/", vbTextCompare)
            If posisiGarisMiring <> 0 Then
                txtBeratBadan.Text = Left(rs5("TinggiBeratBadan"), posisiGarisMiring - 1)
            End If
        End If
    End If
    
    strSQL5 = "Select BeratBadan From PeriksaDiagnosaBeratBadan Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
    Call msubRecFO(rs5, strSQL5)
    If rs5.RecordCount > 0 Then
        If IsNull(rs5("BeratBadan")) = False Then
            If rs5("BeratBadan") <> "0" Then
                txtBeratBadan.Text = rs5("BeratBadan")
            End If
        End If
    End If
    
    strSQL5 = "Select KdRuangan,NamaRuangan From Ruangan Where KdRuangan='" & strLokalKdRuanganTerakhir & "'"
    Call msubDcSource(dcRuangan, rs5, strSQL5)
    If rs5.RecordCount > 0 Then
        dcRuangan.BoundText = rs5("KdRuangan")
        dcRuangan.Text = rs5("NamaRuangan")
    End If
    
    strSQL5 = "Select IdPegawai,NamaLengkap From DataPegawai Where IdPegawai='" & strLokalIdDokterPemeriksa & "'"
    Call msubDcSource(dcDokterPemberiDiagnosa, rs5, strSQL5)
    If rs5.RecordCount > 0 Then
        dcDokterPemberiDiagnosa.BoundText = rs5("IdPegawai")
        dcDokterPemberiDiagnosa.Text = rs5("NamaLengkap")
    End If
    
    cmdHapusDiagnosa.Visible = False
Exit Sub
duaTambahDuaSamaDenganLima:
    Call msubPesanError
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If strLokalNamaFormPengirim = "frmTransaksiPasien" Then
        frmTransaksiPasien.subLoadRiwayatDiagnosa (True)
    End If
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If SSTab1.Tab = 0 Then
        cmdHapusDiagnosa.Visible = False
    ElseIf SSTab1.Tab = 1 Then
        cmdHapusDiagnosa.Visible = True
    ElseIf SSTab1.Tab = 3 Then
        Call subLoadPelayananYangDidapat
    Else
        cmdHapusDiagnosa.Visible = True
        strSQL5 = "Select KdDiagnosa, KdDiagnosaDanJenisDiagnosa From V_PeriksaDiagnosaPasien Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
        Call msubDcSource(dcICD10, rs5, strSQL5)
        
        Call loadDataPeriksaDiagnosaTindakan
    End If
End Sub

Private Sub Timer1_Timer()
'    dcJenisDiagnosa.SetFocus
    dcJenisDiagnosa.SetFocus
    Timer1.Enabled = False
End Sub

Private Sub Timer2_Timer()
    txtCariDiagnosa.SetFocus
    Timer2.Enabled = False
End Sub

'Private Sub Timer3_Timer()
'
'    dcICD10.SetFocus
'    Timer3.Enabled = False
'End Sub

Private Sub txtCariDiagnosa_Change()
    
    If boolMatikanEventChange = True Then Exit Sub
    
'    dgDaftarDiagnosa.Visible = True
    fraDaftarDiagnosa.Visible = True
    strSQLz = "Select KdDiagnosa, NamaDiagnosa From V_Diagnosa Where KdDiagnosa Like '%" & txtCariDiagnosa.Text & "%' Or KodeDiagnosa Like '%" & txtCariDiagnosa.Text & "' Or NamaDiagnosa Like '%" & txtCariDiagnosa.Text & "%'"
    
    Set rsz = Nothing
    rsz.Open strSQLz, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgDaftarDiagnosa.DataSource = rsz
    
    dgDaftarDiagnosa.Columns(1).Width = 9000

End Sub

Private Sub txtCariDiagnosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgDaftarDiagnosa.Visible = True Then
        dgDaftarDiagnosa.SetFocus
        End If
    End If
End Sub


'untuk menyimpan data diagnosa pasien
Private Function sp_PeriksaDiagnosa(adoCommand As ADODB.Command, ParamKodeDiagnosa As String) As Boolean
    On Error GoTo errSimpan
    
    Dim strKdSubInstalasi As String
    
    Set adoCommand = New ADODB.Command
    
    
    sp_PeriksaDiagnosa = False
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, strLokalNoPendaftaran)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, strLokalNoCM)
        
        'Mencari KdSubInstalasi
        sTRSQLE = "Select KdSubInstalasi From RegistrasiRI Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dcRuangan.BoundText & "'"
        Call msubRecFO(rsE, sTRSQLE)
        If rsE.RecordCount > 0 Then strKdSubInstalasi = rsE("KdSubInstalasi")
        
        sTRSQLE = "Select KdSubInstalasi From RegistrasiIGD RI Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dcRuangan.BoundText & "'"
        Call msubRecFO(rsE, sTRSQLE)
        If rsE.RecordCount > 0 Then strKdSubInstalasi = rsE("KdSubInstalasi")
        
        sTRSQLE = "Select KdSubInstalasi From RegistrasiRJ Where NoPendaftaran='" & strLokalNoPendaftaran & "' And KdRuangan='" & dcRuangan.BoundText & "'"
        Call msubRecFO(rsE, sTRSQLE)
        If rsE.RecordCount > 0 Then strKdSubInstalasi = rsE("KdSubInstalasi")
        '------------------------------------------------------------------------------------------------------------------------------------------------------
        
'        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, strLokalKdSubInstalasi)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, strLokalKdSubInstalasi)

'        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, strLokalKdRuanganTerakhir)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        
'        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, strLokalIdDokterPemeriksa)
         .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, dcDokterPemberiDiagnosa.BoundText)
         
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dtpTglPeriksa.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdDiagnosa", adVarChar, adParamInput, 7, ParamKodeDiagnosa)
        .Parameters.Append .CreateParameter("KdJenisDiagnosa", adChar, adParamInput, 2, dcJenisDiagnosa.BoundText)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
'        .Parameters.Append .CreateParameter("KdPenyebabDiagnosa", adSmallInt, adParamInput, , IIf(dcPenyebabDiagnosa.BoundText = "", Null, dcPenyebabDiagnosa.BoundText))
'        .Parameters.Append .CreateParameter("KdInfeksiNosokomial", adVarChar, adParamInput, 2, IIf(dcInfeksiNosokomial.BoundText = "", Null, dcInfeksiNosokomial.BoundText))
'        .Parameters.Append .CreateParameter("KdPenyebabIN", adSmallInt, adParamInput, , IIf(dcPenyebabInfeksiNosokomial.BoundText = "", Null, dcPenyebabInfeksiNosokomial.BoundText))
'        .Parameters.Append .CreateParameter("KdMorfologiNeoplasma", adTinyInt, adParamInput, , IIf(dcMorfologiNeoplasma.BoundText = "", Null, dcMorfologiNeoplasma.BoundText))
'        .Parameters.Append .CreateParameter("KdKetunaanKelainan", adTinyInt, adParamInput, , IIf(dcKetunaanKelainan.BoundText = "", Null, dcKetunaanKelainan.BoundText))
        
        .Parameters.Append .CreateParameter("KdPenyebabDiagnosa", adSmallInt, adParamInput, , Null)
        .Parameters.Append .CreateParameter("KdInfeksiNosokomial", adVarChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("KdPenyebabIN", adSmallInt, adParamInput, , Null)
        .Parameters.Append .CreateParameter("KdMorfologiNeoplasma", adTinyInt, adParamInput, , Null)
        .Parameters.Append .CreateParameter("KdKetunaanKelainan", adTinyInt, adParamInput, , Null)


        .ActiveConnection = dbConn
        .CommandText = "Add_PeriksaDiagnosa"
        .CommandType = adCmdStoredProc
        .Execute
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Data", vbCritical, "Validasi"
        Else
            sp_PeriksaDiagnosa = True
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errSimpan:
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    Call msubPesanError
'    Resume 0
End Function


Private Sub inisialisasiVariabelLokal()
    
    On Error GoTo duaTambahDuaSamaDenganLima
    
    
'    strSQLx = "Select KdSubInstalasi, IdDokter, KdRuangan From RegistrasiRI where NoPendaftaran='" & strLokalNoPendaftaran & "' order by TglMasuk desc"
'    Call msubRecFO(rsx, strSQLx)
'    If rsx.RecordCount > 0 Then
'        If IsNull(rsx("IdDokter")) = True Then
'            MsgBox "Dokter Pemeriksa belum diinput", vbCritical
'            Exit Sub
'        Else
'            strLokalIdDokterPemeriksa = rsx("IdDokter")
'            strLokalKdRuanganTerakhir = rsx("KdRuangan")
'            strLokalKdSubInstalasi = rsx("KdSubInstalasi")
'            strLokalNamaInstalasiTerakhir = "RI"
'        End If
'    Else
'        strSQLx = "Select KdSubInstalasi, KdRuangan, IdDokter From RegistrasiIGD where NoPendaftaran='" & strLokalNoPendaftaran & "' order by TglMasuk desc"
'        Call msubRecFO(rsx, strSQLx)
'        If rsx.RecordCount > 0 Then
'            If IsNull(rsx("IdDokter")) = True Then
'                MsgBox "Dokter Pemeriksa belum diinput", vbCritical
'                Exit Sub
'            Else
'                strLokalIdDokterPemeriksa = rsx("IdDokter")
'                strLokalKdRuanganTerakhir = rsx("KdRuangan")
'                strLokalKdSubInstalasi = rsx("KdSubInstalasi")
'                strLokalNamaInstalasiTerakhir = "IGD"
'            End If
'        End If
        
        strSQLx = "Select KdSubInstalasi, KdRuangan, IdDokter From RegistrasiRJ where NoPendaftaran='" & strLokalNoPendaftaran & "' order by TglMasuk desc"
        Call msubRecFO(rsx, strSQLx)
        If rsx.RecordCount > 0 Then
            If IsNull(rsx("IdDokter")) = True Then
                MsgBox "Dokter Pemeriksa belum diinput", vbCritical
                Exit Sub
            Else
                strLokalIdDokterPemeriksa = rsx("IdDokter")
                strLokalKdRuanganTerakhir = rsx("KdRuangan")
                strLokalKdSubInstalasi = rsx("KdSubInstalasi")
                strLokalNamaInstalasiTerakhir = "RJ"
            End If
            
        End If
'    End If
    
    strSQLx = "Select NamaRuangan From Ruangan Where KdRuangan='" & strLokalKdRuanganTerakhir & "'"
    Call msubRecFO(rsx, strSQLx)
    If rsx.RecordCount > 0 Then
        strLokalNamaRuanganTerakhir = rsx("NamaRuangan")
    End If
    
    Exit Sub
    
duaTambahDuaSamaDenganLima:
Call msubPesanError
'Resume 0
End Sub

Private Sub loadDataPeriksaDiagnosa()
    
    sTRSQLE = "Select KdDiagnosa, JenisDiagnosa, NamaDiagnosa, RuanganPeriksa From V_DataPeriksaDiagnosa Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
    
    Call msubRecFO(rsE, sTRSQLE)
    Set dgDaftarPeriksaDiagnosa.DataSource = rsE

End Sub

Private Sub loadDataPeriksaDiagnosaTindakan()
    
    sTRSQLE = "Select * From V_PeriksaDiagnosaTindakan Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
    
    Call msubRecFO(rsE, sTRSQLE)
    Set dgDaftarPeriksaDiagnosaTindakan.DataSource = rsE

End Sub

Private Sub loadDataPeriksaDiagnosaDariPerawat()
    
    sTRSQLE = "Select KdRuangan, NamaRuangan, Diagnosa From V_DataPeriksaDiagnosaDariPerawat Where NoPendaftaran='" & strLokalNoPendaftaran & "'"
    
    Call msubRecFO(rsE, sTRSQLE)
    Set dgDiagnosaDariPerawat.DataSource = rsE
    
    dgDiagnosaDariPerawat.Columns("KdRuangan").Width = 0

End Sub

'Store procedure untuk menghapus diagnosa
Private Sub sp_DelDiagnosa(ByVal adoCommand As ADODB.Command, ParamKdDiagnosa As String)
Dim rsNew As New ADODB.recordset
    With adoCommand
        
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, strLokalNoPendaftaran)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, strLokalKdRuanganTerakhir)
        .Parameters.Append .CreateParameter("KdDiagnosa", adVarChar, adParamInput, 7, ParamKdDiagnosa)
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dtpTglPeriksa, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, strLokalKdSubInstalasi)
        .Parameters.Append .CreateParameter("StatusKasus", adChar, adParamInput, 4, Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, Null)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_Diagnosa"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penghapusan Diagnosa Pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Delete_Diagnosa")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub


Private Sub txtCariDiagnosaTindakan_Change()
    
    If boolMatikanEventChange = True Then Exit Sub
    
    fraDaftarDiagnosaTindakan.Visible = True
    strSQLz = "Select KdDiagnosaTindakan, DiagnosaTindakan From DiagnosaTindakan Where KdDiagnosaTindakan Like '%" & txtCariDiagnosaTindakan.Text & "%' Or KodeDiagnosaT Like '%" & txtCariDiagnosaTindakan.Text & "' Or DiagnosaTindakan Like '%" & txtCariDiagnosaTindakan.Text & "%'"
    
    Set rsz = Nothing
    rsz.Open strSQLz, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgDaftarDiagnosaTindakan.DataSource = rsz
    
    dgDaftarDiagnosaTindakan.Columns(1).Width = 9000
End Sub

Private Sub txtCariDiagnosaTindakan_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        If dgDaftarDiagnosaTindakan.Visible = True Then
            dgDaftarDiagnosaTindakan.SetFocus
        End If
    End If
    
End Sub

Private Function sp_AUDDetailPeriksaDiagnosa(adoCommand As ADODB.Command, ParamKdICD10 As String, ParamKdICD9 As String, f_Status As String) As Boolean
    On Error GoTo hell
    Set adoCommand = New ADODB.Command
    sp_AUDDetailPeriksaDiagnosa = False
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, strLokalNoPendaftaran)
        .Parameters.Append .CreateParameter("KdDiagnosa", adVarChar, adParamInput, 7, ParamKdICD10)
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dtpTglPeriksa.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdDiagnosaTindakan", adVarChar, adParamInput, 7, ParamKdICD9)
        .Parameters.Append .CreateParameter("KdJenisDiagnosaTindakan", adChar, adParamInput, 2, dcJenisDiagnosaTindakan.BoundText)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, f_Status)

        .ActiveConnection = dbConn
        .CommandText = "AUD_DetailPeriksaDiagnosa"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Data", vbCritical, "Validasi"
        Else
            sp_AUDDetailPeriksaDiagnosa = True
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
hell:
    sp_AUDDetailPeriksaDiagnosa = False
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    Call msubPesanError
End Function

Private Function cekVariabelLokalKosong() As String
    
    cekVariabelLokalKosong = ""
    
    If strLokalKdSubInstalasi = "" Then
        cekVariabelLokalKosong = "Sub instalasi kosong"
    End If
    
    If strLokalKdRuanganTerakhir = "" Then
        cekVariabelLokalKosong = "Ruangan periksa diagnosa Kosong"
    End If
    
    If strLokalIdDokterPemeriksa = "" Then
        cekVariabelLokalKosong = "Dokter pemberi diagnosa kosong"
    End If
    

End Function

Public Sub subLoadPelayananYangDidapat()
On Error GoTo duaTambahDuaSamaDenganLima
strSQL = "SELECT TglPelayanan, JenisPelayanan, NamaPelayanan, NamaRuangan " _
            & "FROM V_BiayaPelayananTindakan WHERE " _
            & "NoPendaftaran = '" & mstrNoPen & "' ORDER BY TglPelayanan DESC "
Set rs = Nothing
rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
Set dgRiwayatPelayanan.DataSource = rs
With dgRiwayatPelayanan
    .Columns("TglPelayanan").Width = 2000
    .Columns("JenisPelayanan").Width = 2000
    .Columns("NamaPelayanan").Width = 4000
    .Columns("NamaRuangan").Width = 2000
End With
Exit Sub

duaTambahDuaSamaDenganLima:
    Call msubPesanError
End Sub


