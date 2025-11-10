VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmTindakan_New 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Pelayanan Tindakan"
   ClientHeight    =   8835
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   15255
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTindakan_New.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8835
   ScaleWidth      =   15255
   Begin VB.TextBox txtNamaFormPengirim 
      Height          =   375
      Left            =   0
      TabIndex        =   29
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   2295
   End
   Begin MSComctlLib.ListView lvPemeriksa 
      Height          =   1815
      Left            =   4320
      TabIndex        =   20
      Top             =   -720
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   3201
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      HideColumnHeaders=   -1  'True
      Checkboxes      =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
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
      NumItems        =   1
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Nama Pemeriksa"
         Object.Width           =   2540
      EndProperty
   End
   Begin VB.Frame fraPelayanan 
      Caption         =   "Data Pelayanan Tindakan"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   -9240
      TabIndex        =   17
      Top             =   -600
      Visible         =   0   'False
      Width           =   9855
      Begin MSDataGridLib.DataGrid dgPelayanan 
         Height          =   2295
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   4048
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         HeadLines       =   2
         RowHeight       =   16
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
            AllowRowSizing  =   0   'False
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame fraDokter 
      Caption         =   "Data Dokter Pemeriksa"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Left            =   6360
      TabIndex        =   15
      Top             =   9720
      Visible         =   0   'False
      Width           =   8895
      Begin MSDataGridLib.DataGrid dgDokter 
         Height          =   2295
         Left            =   240
         TabIndex        =   16
         Top             =   360
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   4048
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         HeadLines       =   2
         RowHeight       =   16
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
            AllowRowSizing  =   0   'False
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame fradoa 
      Caption         =   "Daftar Layanan Obat && Alkes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   0
      TabIndex        =   18
      Top             =   9720
      Width           =   11415
      Begin MSFlexGridLib.MSFlexGrid fgDOA 
         Height          =   1335
         Left            =   240
         TabIndex        =   19
         Top             =   240
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   2355
         _Version        =   393216
         Rows            =   50
         Cols            =   10
         FixedCols       =   0
         BackColor       =   16777215
         BackColorFixed  =   8577768
         ForeColorFixed  =   -2147483627
         ForeColorSel    =   -2147483628
         BackColorBkg    =   16777215
         FocusRect       =   0
         HighLight       =   2
         FillStyle       =   1
         GridLines       =   3
         SelectionMode   =   1
         AllowUserResizing=   1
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
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Daftar Layanan Tindakan"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   0
      TabIndex        =   22
      Top             =   6120
      Width           =   15255
      Begin MSComctlLib.StatusBar StatusBar2 
         Height          =   375
         Left            =   120
         TabIndex        =   43
         Top             =   2160
         Width           =   15015
         _ExtentX        =   26485
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
            NumPanels       =   1
            BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
               Alignment       =   1
               AutoSize        =   1
               Object.Width           =   26432
               Text            =   "Cetak Bukti Pemeriksaan ( F1)"
               TextSave        =   "Cetak Bukti Pemeriksaan ( F1)"
            EndProperty
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtIsi 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   3360
         TabIndex        =   37
         Top             =   1440
         Visible         =   0   'False
         Width           =   1215
      End
      Begin MSComctlLib.StatusBar StatusBar1 
         Height          =   375
         Left            =   120
         TabIndex        =   31
         Top             =   2160
         Width           =   9495
         _ExtentX        =   16748
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
            NumPanels       =   1
            BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
               Alignment       =   1
               AutoSize        =   1
               Object.Visible         =   0   'False
               Object.Width           =   15849
               Text            =   "F1 - Rincian Biaya Pelayanan"
               TextSave        =   "F1 - Rincian Biaya Pelayanan"
            EndProperty
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid fgPelayanan 
         Height          =   1815
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   15015
         _ExtentX        =   26485
         _ExtentY        =   3201
         _Version        =   393216
         Rows            =   50
         Cols            =   5
         FixedCols       =   0
         BackColorFixed  =   8577768
         BackColorBkg    =   16777215
         FocusRect       =   2
         HighLight       =   2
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   5
         _Band(0).GridLinesBand=   1
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
   End
   Begin VB.Frame fraPPelayanan 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   0
      TabIndex        =   24
      Top             =   1920
      Width           =   15255
      Begin VB.TextBox txtNamaPelayanan 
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
         Left            =   120
         TabIndex        =   40
         Top             =   840
         Width           =   7455
      End
      Begin VB.CommandButton cmdTambah 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Tambah"
         Height          =   600
         Left            =   9960
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   480
         Width           =   1215
      End
      Begin VB.CheckBox chkRuanganPelayanan 
         Caption         =   "Ruangan Pelayanan"
         Height          =   255
         Left            =   120
         TabIndex        =   46
         Top             =   240
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.CommandButton cmdLihat 
         Caption         =   "Lihat"
         Height          =   615
         Left            =   9960
         TabIndex        =   42
         Top             =   480
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtNamaPel 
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
         Height          =   315
         Left            =   2160
         TabIndex        =   41
         Top             =   840
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.CheckBox chkJenisPemeriksaan 
         Appearance      =   0  'Flat
         Caption         =   "Jenis Pemeriksaan"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   39
         Top             =   600
         Width           =   1935
      End
      Begin VB.CheckBox chkNamaPelayanan 
         Appearance      =   0  'Flat
         Caption         =   "Nama Pelayanan"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2160
         TabIndex        =   38
         Top             =   600
         Width           =   1815
      End
      Begin VB.CommandButton cmdBatal 
         Caption         =   "Tutu&p"
         Height          =   600
         Left            =   13920
         TabIndex        =   36
         Top             =   480
         Width           =   1215
      End
      Begin VB.CommandButton cmdSimpan 
         BackColor       =   &H00C0FFC0&
         Caption         =   "&Simpan"
         Height          =   600
         Left            =   12600
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   480
         Width           =   1215
      End
      Begin VB.CommandButton cmdHapus 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&Hapus"
         Height          =   600
         Left            =   11280
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   480
         Width           =   1215
      End
      Begin MSDataListLib.DataCombo dcNamaLabLuar 
         Height          =   360
         Left            =   9240
         TabIndex        =   13
         Top             =   480
         Visible         =   0   'False
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   635
         _Version        =   393216
         Enabled         =   0   'False
         Appearance      =   0
         Style           =   2
         Text            =   "DataCombo1"
      End
      Begin VB.CheckBox chkLabLuar 
         Caption         =   "Laboratorium  Rujukan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   9240
         TabIndex        =   12
         Top             =   240
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.OptionButton optNonPaket 
         Caption         =   " Non Paket"
         Height          =   375
         Left            =   9360
         TabIndex        =   11
         Top             =   550
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optPaket 
         Caption         =   " Paket"
         Height          =   375
         Left            =   9360
         TabIndex        =   10
         Top             =   240
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox txtKuantitas 
         Alignment       =   1  'Right Justify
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
         Left            =   8640
         MaxLength       =   3
         TabIndex        =   9
         Text            =   "1"
         Top             =   480
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CheckBox chkAPBD 
         Caption         =   "Pos APBD"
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
         Height          =   255
         Left            =   8520
         TabIndex        =   14
         Top             =   240
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSDataListLib.DataCombo dcRuanganTujuanTindakan 
         Height          =   360
         Left            =   2520
         TabIndex        =   45
         Top             =   240
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         _Version        =   393216
         Enabled         =   0   'False
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Jumlah"
         Height          =   240
         Left            =   8640
         TabIndex        =   25
         Top             =   240
         Visible         =   0   'False
         Width           =   600
      End
   End
   Begin VB.Frame fraPDokter 
      Height          =   975
      Left            =   0
      TabIndex        =   26
      Top             =   960
      Width           =   15255
      Begin VB.TextBox txtDokter2 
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
         Left            =   5280
         TabIndex        =   30
         Top             =   960
         Visible         =   0   'False
         Width           =   2775
      End
      Begin VB.CheckBox chkDelegasi 
         Caption         =   "Di Delegasikan"
         Height          =   255
         Left            =   6600
         TabIndex        =   1
         Top             =   960
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Frame Frame1 
         Caption         =   "Status CITO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   13560
         TabIndex        =   27
         Top             =   240
         Width           =   1575
         Begin VB.OptionButton optCito 
            Caption         =   "Ya"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   6
            Top             =   240
            Width           =   615
         End
         Begin VB.OptionButton optCito 
            Caption         =   "Tidak"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   720
            TabIndex        =   7
            Top             =   240
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.CheckBox chkPerawat 
         Caption         =   "Paramedis"
         Height          =   255
         Left            =   9240
         TabIndex        =   4
         Top             =   240
         Width           =   1935
      End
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
         Left            =   4920
         TabIndex        =   3
         Top             =   525
         Width           =   4215
      End
      Begin VB.TextBox txtNamaPerawat 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   9240
         TabIndex        =   5
         Text            =   "txtNamaPerawat"
         Top             =   525
         Width           =   4215
      End
      Begin MSComCtl2.DTPicker dtpTglPeriksa 
         Height          =   330
         Left            =   240
         TabIndex        =   0
         Top             =   525
         Width           =   4575
         _ExtentX        =   8070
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
         CustomFormat    =   "dd MMMM yyyy HH:mm:ss"
         Format          =   119406595
         UpDown          =   -1  'True
         CurrentDate     =   37823
      End
      Begin VB.CheckBox chkDilayaniDokter 
         Caption         =   "Dokter Pemeriksa "
         Height          =   225
         Left            =   4920
         TabIndex        =   2
         Top             =   240
         Value           =   1  'Checked
         Width           =   1815
      End
      Begin VB.CheckBox chkDokter 
         Caption         =   "Dokter Ruangan"
         Height          =   240
         Left            =   7440
         TabIndex        =   44
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tanggal Periksa"
         Height          =   240
         Index           =   2
         Left            =   240
         TabIndex        =   28
         Top             =   240
         Width           =   1365
      End
   End
   Begin MSFlexGridLib.MSFlexGrid fgPerawatPerPelayanan 
      Height          =   1215
      Left            =   8880
      TabIndex        =   21
      Top             =   5760
      Visible         =   0   'False
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   2143
      _Version        =   393216
      FixedCols       =   0
   End
   Begin MSComctlLib.ListView lvPelayanan 
      Height          =   2775
      Left            =   0
      TabIndex        =   32
      Top             =   3240
      Width           =   15255
      _ExtentX        =   26908
      _ExtentY        =   4895
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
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
      NumItems        =   4
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Kode"
         Object.Width           =   2646
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Jenis Pelayanan"
         Object.Width           =   7938
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Nama Pelayanan"
         Object.Width           =   11466
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   3
         Text            =   "Tarif"
         Object.Width           =   2540
      EndProperty
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmTindakan_New.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmTindakan_New.frx":368B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13455
   End
End
Attribute VB_Name = "frmTindakan_New"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strFilterPelayanan As String
Dim strCito As String
Dim strKodePelayananRS As String
Dim curBiaya As Currency
Dim curJP As Currency
Dim intJmlPelayanan As Integer
Dim strKdKelas As String
Dim strKelas As String
Dim strKdJenisTarif As String
Dim strJenisTarif As String
Dim bolDateTgl As Boolean
Dim intBarang As Integer
Dim intJmlBarang As Integer
Dim intMaxJmlBarang As Integer
'-----------------------**--Yang ditambah--**-----------------------
Dim strStatusAPBD As String

Dim subKdPemeriksa() As String
Dim strKdPelayanan() As String
Dim subJmlTotal As Integer
Dim subJmlTotalPely As Integer

Dim curTarifCito As Currency
Dim subcurTarifBiayaSatuan As Currency
Dim subcurTarifHargaSatuan As Currency
Dim mstrKdDokter2 As String
Dim strPilihGrid As String
Public oListViewItem As ListItem

Dim blnTambahData As Boolean

'Untuk meload data dokter delegasi di grid
Private Sub subLoadDokter2()
'    On Error Resume Next
    strSQL = "SELECT KodeDokter AS [Kode Dokter],NamaDokter AS [Nama Dokter],JK,Jabatan FROM V_DaftarDokter WHERE NamaDokter like '%" & txtDokter2.Text & "%'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    mintJmlDokter = rs.RecordCount
    With dgDokter
        Set .DataSource = rs
        .Columns(0).Width = 1200
        .Columns(1).Width = 3000
        .Columns(2).Width = 400
        .Columns(3).Width = 3000
    End With
    fraDokter.Left = 4000
    fraDokter.Top = 1920
End Sub

Private Function sp_DelegasiBiayaPelayanan(f_NoPendaftaran As String, f_KdRuangan As String, f_KdPelayananRS As String, f_tglPelayanan As Date, f_IdDokterDelegasi As String) As Boolean
On Error GoTo errLoad

    sp_DelegasiBiayaPelayanan = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, f_NoPendaftaran)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, f_KdRuangan)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, f_KdPelayananRS)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(f_tglPelayanan, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("StatusDelegasi", adChar, adParamInput, 1, "Y")
        .Parameters.Append .CreateParameter("IdDokterDelegasi", adChar, adParamInput, 10, IIf(f_IdDokterDelegasi = "", Null, f_IdDokterDelegasi))
    
        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_DelegasiBiayaPelayanan"
        .CommandType = adCmdStoredProc
        .Execute
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing
Exit Function
errLoad:
    sp_DelegasiBiayaPelayanan = False
    Call msubPesanError("sp_DelegasiBiayaPelayanan")
End Function

Private Sub Check1_Click()

End Sub

Private Sub chkAPBD_Click()
    If chkAPBD.Value = 1 Then
        strStatusAPBD = "01"
    Else
        strStatusAPBD = "02"
    End If
End Sub

Private Sub chkAPBD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNamaPelayanan.SetFocus
End Sub

Private Sub chkDelegasi_Click()
If chkDelegasi.Value = vbChecked Then
If MsgBox("Akan Didelegasikan Ke Dokter Atau Paramedis ?? " & vbCrLf & "Pilih YES Untuk DOKTER atau Pilih NO Untuk PARAMEDIS ", vbYesNo, "Validasi") = vbYes Then
    chkPerawat.Value = vbUnchecked
    chkPerawat.Enabled = False
    txtDokter2.Enabled = True
    lvPemeriksa.Enabled = False
Else
    chkPerawat.Value = vbChecked
    chkPerawat.Enabled = True
    txtDokter2.Enabled = False
    lvPemeriksa.Enabled = True
End If
Else
    chkPerawat.Value = vbChecked
    chkPerawat.Enabled = True
    txtDokter2.Enabled = False
    lvPemeriksa.Enabled = True
End If
End Sub

Private Sub chkDelegasi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then If chkDelegasi.Value = 1 Then txtDokter2.SetFocus Else chkPerawat.SetFocus
End Sub

Private Sub chkDilayaniDokter_Click()
On Error GoTo errLoad
    
    If chkDilayaniDokter.Value = 0 Then
        txtDokter.Enabled = False
        txtDokter.Text = ""
        If fraDokter.Visible = True Then fraDokter.Visible = False
    Else
        txtDokter.Enabled = True
    
        strSQL = "SELECT dbo.RegistrasiRadiology.IdDokter, dbo.DataPegawai.NamaLengkap " & _
            " FROM dbo.RegistrasiRadiology INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRadiology.IdDokter = dbo.DataPegawai.IdPegawai " & _
            " WHERE (dbo.RegistrasiRadiology.NoPendaftaran = '" & mstrNoPen & "')"
        Call msubRecFO(rs, strSQL)
        
        If Not rs.EOF Then
            txtDokter.Text = rs(1).Value
            mstrKdDokter = rs(0).Value
            intJmlDokter = rs.RecordCount
            fraDokter.Visible = False
        End If
    End If
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub chkDilayaniDokter_KeyPress(KeyAscii As Integer)
    '/-------------------------------\
    '|------Tambahan 2005-03-29------|
    If KeyAscii = 13 Then
        If chkDilayaniDokter.Value = 0 Then
            optCito(0).SetFocus
        Else
            txtDokter.SetFocus
        End If
    End If
    '\-------------------------------/
End Sub

Private Sub chkJenisPemeriksaan_Click()
 If chkJenisPemeriksaan.Value = vbChecked Then
    'Call subSetGidPelayanan
    chkNamaPelayanan.Value = vbUnchecked
    chkNamaPelayanan.Enabled = False
Else
    chkNamaPelayanan.Value = vbChecked
    chkNamaPelayanan.Enabled = True
 End If
End Sub

Private Sub chkLabLuar_Click()
    If chkLabLuar.Value = vbChecked Then
        dcNamaLabLuar.Enabled = True
    Else
        dcNamaLabLuar.Enabled = False
    End If
End Sub

Private Sub chkLabLuar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If chkLabLuar.Value = vbChecked Then dcNamaLabLuar.SetFocus Else cmdTambah.SetFocus
    End If
End Sub

Private Sub chkNamaPelayanan_Click()
 If chkNamaPelayanan.Value = vbChecked Then
    'txtNamaPel.Enabled = True
    chkJenisPemeriksaan.Value = vbUnchecked
    chkJenisPemeriksaan.Enabled = False
Else
    'txtNamaPel.Enabled = False
    chkJenisPemeriksaan.Value = vbChecked
    chkJenisPemeriksaan.Enabled = True
 End If
End Sub

Private Sub chkPerawat_Click()
Dim IdPegawaiBantuan As String
    If chkPerawat.Value = vbChecked Then
'        strSQL = "SELECT IdPegawai FROM V_DaftarPemeriksaPasien WHERE (IdPegawai = '" & strIDPegawaiAktif & "')"
        strSQL = "SELECT IdPegawai , [Nama Pemeriksa] FROM V_DaftarPemeriksaPasien WHERE (IdPegawai = (SELECT Value FROM dbo.SettingGlobal WHERE Prefix = 'IdPegawaiPerawat'))"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
'            txtNamaPerawat.Text = strNmPegawai
            IdPegawaiBantuan = rs("IdPegawai").Value
            txtNamaPerawat.Text = rs("Nama Pemeriksa").Value
            If lvPemeriksa.ListItems.Count > 0 Then
'                lvPemeriksa.ListItems.Item("key" & strIDPegawaiAktif).Checked = True
                lvPemeriksa.ListItems.Item("key" & IdPegawaiBantuan).Checked = True
'                Call lvPemeriksa_ItemCheck(lvPemeriksa.ListItems.Item("key" & strIDPegawaiAktif))
                Call lvPemeriksa_ItemCheck(lvPemeriksa.ListItems.Item("key" & IdPegawaiBantuan))
            End If
        Else
            txtNamaPerawat.Text = ""
        End If
    Else
        txtNamaPerawat.Text = ""
        If lvPemeriksa.ListItems.Count > 0 Then
'            lvPemeriksa.ListItems.Item("key" & strIDPegawaiAktif).Checked = False
'            Call lvPemeriksa_ItemCheck(lvPemeriksa.ListItems.Item("key" & strIDPegawaiAktif))
            
            For i = 1 To lvPemeriksa.ListItems.Count
                If lvPemeriksa.ListItems.Item(i).Checked = True Then
                    lvPemeriksa.ListItems.Item(i).Checked = False
                    Call lvPemeriksa_ItemCheck(lvPemeriksa.ListItems.Item(i))
                End If
            Next i
        End If
    End If
    lvPemeriksa.Visible = False
End Sub

Private Sub chkPerawat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If chkPerawat.Value = vbChecked Then
            txtNamaPerawat.SetFocus
        Else
            optCito(1).SetFocus
        End If
    End If
End Sub

Private Sub chkRuanganPelayanan_Click()
If chkRuanganPelayanan.Value = vbChecked Then
    dcRuanganTujuanTindakan.Enabled = True
Else
    dcRuanganTujuanTindakan.Text = ""
    dcRuanganTujuanTindakan.Enabled = False
End If
End Sub

Private Sub cmdbatal_Click()
    If cmdSimpan.Enabled = True Then
        If MsgBox("Simpan data tindakan pasien?", vbQuestion + vbYesNo, "Konfirmasi") = vbYes Then
            Call CmdSimpan_Click
            Exit Sub
        End If
    End If
    mstrKdDokter = ""
    mstrNamaDokter = ""
    Unload Me
End Sub

Private Sub cmdHapus_Click()
Dim h As Integer
    With fgPelayanan
        If .Row = .Rows Then Exit Sub
        If .Row = 0 Then Exit Sub
        If .TextMatrix(.Row, 0) = "" Then Exit Sub
        h = 1
        Do While h <= fgDOA.Rows - 2
            If fgDOA.TextMatrix(h, 9) = .TextMatrix(.Row, 0) Then
'-----------------------**--Yang ditambah--**-----------------------
                For j = 1 To intMaxJmlBarang
                    If typBarang(j).strkdbarang = fgDOA.TextMatrix(h, 0) Then
                        If fgDOA.TextMatrix(h, 5) = "S" Then
                            typBarang(j).intJmlTempTotal = typBarang(j).intJmlTempTotal + (fgDOA.TextMatrix(h, 3) * typBarang(j).intJmlTerkecil)
                        Else
                            typBarang(j).intJmlTempTotal = typBarang(j).intJmlTempTotal + fgDOA.TextMatrix(h, 3)
                        End If
                    End If
                Next j
'-----------------------**--Yang ditambah--**-----------------------
'                fgDOA.RemoveItem h
                Call msubRemoveItem(fgDOA, h)
                h = 0
            End If
            h = h + 1
        Loop
'-----------------------**--Yang ditambah--**-----------------------
        For j = 1 To intMaxJmlBarang
            For h = 1 To fgDOA.Rows - 1
                If typBarang(j).strkdbarang = fgDOA.TextMatrix(h, 0) Then Exit For
                If h = fgDOA.Rows - 1 Then
                    intMaxJmlBarang = intMaxJmlBarang - 1
                    If intMaxJmlBarang < 0 Then intMaxJmlBarang = 0
                End If
            Next h
        Next j
'-----------------------**--Yang ditambah--**-----------------------
'        .RemoveItem .Row
        Call msubRemoveItem(fgPelayanan, .Row)
    End With
End Sub

Private Sub cmdLihat_Click()
    frmRencanaTindakan.Show
End Sub

Private Sub CmdSimpan_Click()
On Error GoTo hell


    If funcCekValidasi = False Then Exit Sub
    Call subEnableButtonReg(False)
'MULAI TRANSASC
'dbConn.BeginTrans
    For i = 1 To fgPelayanan.Rows - 2
        If sp_BiayaPelayanan(dbcmd, fgPelayanan.TextMatrix(i, 0), CCur(fgPelayanan.TextMatrix(i, 3)), fgPelayanan.TextMatrix(i, 2), fgPelayanan.TextMatrix(i, 9), fgPelayanan.TextMatrix(i, 6), fgPelayanan.TextMatrix(i, 7), CCur(fgPelayanan.TextMatrix(i, 8)), fgPelayanan.TextMatrix(i, 10)) = False Then Exit Sub
            If chkDelegasi.Value = vbChecked Then If sp_DelegasiBiayaPelayanan(mstrNoPen, mstrKdRuangan, fgPelayanan.TextMatrix(i, 0), fgPelayanan.TextMatrix(i, 9), fgPelayanan.TextMatrix(i, 11)) = False Then Exit Sub
    Next i
    
   ' If chkPerawat.Value = Checked Then
        For i = 1 To fgPerawatPerPelayanan.Rows - 1
            With fgPerawatPerPelayanan
                If sp_PetugasPemeriksaBP(.TextMatrix(i, 2), .TextMatrix(i, 3), .TextMatrix(i, 4), .TextMatrix(i, 5)) = False Then Exit Sub
            End With
        Next i
   ' End If
   
   'Update status sudah jika ada tindakan
        Set rs = Nothing
            strQuery = "Update PasienRujukan set StatusPeriksa='Y' where NoPendaftaran='" & mstrNoPen & "' AND TglDirujuk='" & Format(mdTglRujuk, "yyyy/MM/dd HH:mm:ss") & "'"
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
        Set rs = Nothing

   
   
  bolDateTgl = False
Dim adoCommand As New ADODB.Command
    If fgDOA.Rows = 2 Then GoTo stepNonPaketSemua
    For i = 1 To fgDOA.Rows - 2
        With adoCommand
            .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
            .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, fgDOA.TextMatrix(i, 0))
            .Parameters.Append .CreateParameter("KdAsal", adChar, adParamInput, 2, fgDOA.TextMatrix(i, 2))
            .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
            .Parameters.Append .CreateParameter("Satuan", adChar, adParamInput, 1, fgDOA.TextMatrix(i, 5))
            .Parameters.Append .CreateParameter("JmlBrg", adInteger, adParamInput, , fgDOA.TextMatrix(i, 3))
            .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
            .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, mstrKdKelas)
            .Parameters.Append .CreateParameter("HargaSatuan", adCurrency, adParamInput, , CCur(fgDOA.TextMatrix(i, 4)))
            .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(fgDOA.TextMatrix(i, 7), "yyyy/MM/dd HH:mm:ss"))
            .Parameters.Append .CreateParameter("NoLabRad", adChar, adParamInput, 10, mstrNoLab)
            .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, fgDOA.TextMatrix(i, 6))
            .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
            .Parameters.Append .CreateParameter("IdPegawai2", adChar, adParamInput, 10, Null)
            
            .ActiveConnection = dbConn
            .CommandText = "dbo.Add_PemakaianObatAlkes"
            .CommandType = adCmdStoredProc
            .Execute
            
            If Not (.Parameters("RETURN_VALUE").Value = 0) Then
                MsgBox "Ada Kesalahan dalam Penyimpanan Biaya Pelayanan Pasien", vbCritical, "Validasi"
'-----------------------**--Yang ditambah--**-----------------------
                Call deleteADOCommandParameters(adoCommand)
                Set adoCommand = Nothing
                GoTo stepErrorPaket
'-----------------------**--Yang ditambah--**-----------------------
                
            End If
            Call deleteADOCommandParameters(adoCommand)
            Set adoCommand = Nothing
        End With
    Next i
stepNonPaketSemua:
'    MsgBox "Pemasukan Biaya Pelayanan Pasien Sukses", vbInformation, "Informasi"
'-----------------------**--Yang ditambah--**-----------------------
stepErrorPaket:
'-----------------------**--Yang ditambah--**-----------------------
    If txtNamaFormPengirim.Text = "frmTransaksiPasien" Then
        frmTransaksiPasien.subLoadPelayananDidapat
        frmTransaksiPasien.subPemakaianObatAlkes
''        frmTransaksiPasien.subLoadRiwayatPemeriksaan
    End If
    

    Call Add_HistoryLoginActivity("Add_BiayaPelayananPenunjangM+Add_PetugasPemeriksaBP+Add_PemakaianObatAlkes")
    If chkDelegasi.Value = vbChecked Then Call Add_HistoryLoginActivity("Add_DelegasiBiayaPelayanan")
    
    Call subSetGidPelayanan
    subJmlTotalPely = 0
    'lvPelayanan.ListItems.Clear
    
'CommitsTransaksi / insert transaksi ke tabel
'dbConn.CommitTrans
Exit Sub
hell:
    'membatalkan semua transaksi ke tabel
    'dbConn.RollbackTrans
    Call msubPesanError(Me.Caption)
'    Resume 0
End Sub

Private Sub cmdTambah_Click()
Dim i As Integer
Dim j As Integer
Dim h As Integer
Dim adocmd As New ADODB.Command
On Error Resume Next
    If chkDilayaniDokter.Value = vbChecked Then
        If mstrKdDokter = "" Then
            MsgBox "Pilih dulu Dokter Pemeriksa Pasien", vbCritical, "Validasi"
            txtDokter.SetFocus
            Exit Sub
        End If
    End If
    
    If chkDelegasi.Value = vbChecked And chkPerawat.Value = vbUnchecked Then
        If txtDokter2.Text = "" Then
            MsgBox "Pilih dulu Dokter yg didelegasikan!!", vbCritical, "Validasi"
            txtDokter2.SetFocus
            Exit Sub
        End If
    End If

    If chkPerawat.Value = vbChecked And subJmlTotal = 0 Then
        Call chkPerawat_Click
'        MsgBox "Nama perawat kosong", vbCritical, "Validasi"
'        lvPemeriksa.Visible = True
'        txtNamaPerawat.SetFocus
'        Exit Sub
    End If
    
    If chkLabLuar.Value = vbChecked Then
        If dcNamaLabLuar.MatchedWithList = False Then
            MsgBox "Nama lab luar kosong", vbExclamation, "Validasi"
            dcNamaLabLuar.SetFocus
            Exit Sub
        End If
    End If
    
   ' If strKodePelayananRS = "" Then txtNamaPelayanan.SetFocus:   Exit Sub
    If optNonPaket.Value = True Then GoTo stepNonPaket
    Dim dTglPlyn As Date
    dTglPlyn = Now
    strSQL = "Select * FROM V_PaketPelayananObatAlkes WHERE KdPelayananRS='" & strKodePelayananRS & "' AND KdKelompokPasien = '" & mstrKdJenisPasien & "' AND IdPenjamin = '" & mstrKdPenjaminPasien & "'"
    Call msubRecFO(rs, strSQL)

'-----------------------**--Yang ditambah--**-----------------------
    For i = 1 To rs.RecordCount
        'cek data barang & asal barang di grid paket obat alkes
        For j = 1 To fgDOA.Rows - 1
            'barang dengan asal barang tersebut sudah ada di grid obat alkes
            If fgDOA.TextMatrix(j, 0) = rs("KdBarang").Value And fgDOA.TextMatrix(j, 2) = rs("KdAsal").Value Then
                For h = 1 To intMaxJmlBarang
                    If typBarang(h).strkdbarang = rs("KdBarang").Value And typBarang(h).strKdAsal = rs("KdAsal").Value Then
                        intJmlBarang = h
                        GoTo stepCekStokBarang
                    End If
                Next h
            End If
            'sampai data terakhir data barang tidak ada di grid obat alkes
            If j = fgDOA.Rows - 1 Then
                'tambahkan data total barang yang terpakai
                intMaxJmlBarang = intMaxJmlBarang + 1
                intJmlBarang = intMaxJmlBarang
ReDim Preserve typBarang(intMaxJmlBarang)
                strSQL = "SELECT JmlTerkecil,JmlTotalBarangTemp,NamaBarang FROM " _
                    & "V_StokBarangTempRuangan WHERE KdBarang='" _
                    & rs("KdBarang").Value & "' AND KdAsal='" _
                    & rs("KdAsal").Value & "' AND KdRuangan='" _
                    & mstrKdRuangan & "'"
                Set rsB = Nothing
                rsB.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
                typBarang(intJmlBarang).strkdbarang = rs("KdBarang").Value
                typBarang(intJmlBarang).strNamaBarang = rsB("NamaBarang").Value
                typBarang(intJmlBarang).strKdAsal = rs("KdAsal").Value
                typBarang(intJmlBarang).intJmlTerkecil = rsB("JmlTerkecil").Value
                typBarang(intJmlBarang).intJmlTempTotal = rsB("JmlTotalBarangTemp").Value
            End If
        Next j

stepCekStokBarang:
        If funcCekStokBarang(intJmlBarang, rs("SatuanJml"), (CInt(txtKuantitas) * rs("JmlBarang").Value)) = False Then
            'hapus grid obat alkes dengan kode pelayanan tersebut
            h = 1
            Do While h <= fgDOA.Rows - 2
                If fgDOA.TextMatrix(h, 9) = strKodePelayananRS Then
                    For j = 1 To intMaxJmlBarang
                        If typBarang(j).strkdbarang = fgDOA.TextMatrix(h, 0) Then
                            If fgDOA.TextMatrix(h, 5) = "S" Then
                                typBarang(j).intJmlTempTotal = typBarang(j).intJmlTempTotal + (fgDOA.TextMatrix(h, 3) * typBarang(j).intJmlTerkecil)
                            Else
                                typBarang(j).intJmlTempTotal = typBarang(j).intJmlTempTotal + fgDOA.TextMatrix(h, 3)
                            End If
                        End If
                    Next j
                    fgDOA.RemoveItem h
                    h = 0
                End If
                h = h + 1
            Loop
            h = 1
            For j = 1 To intMaxJmlBarang
                For h = 1 To fgDOA.Rows - 1
                    If typBarang(j).strkdbarang = fgDOA.TextMatrix(h, 0) Then Exit For
                    If h = fgDOA.Rows - 1 Then
                        intMaxJmlBarang = intMaxJmlBarang - 1
                        If intMaxJmlBarang < 0 Then intMaxJmlBarang = 0
                    End If
                Next h
            Next j
            Exit Sub
        End If
'-----------------------**--Yang ditambah--**-----------------------
        With fgDOA
            mintRowNow = .Rows - 1
            .TextMatrix(mintRowNow, 0) = rs("KdBarang").Value
            .TextMatrix(mintRowNow, 1) = rs("NamaBarang").Value
            .TextMatrix(mintRowNow, 2) = rs("KdAsal").Value
            .TextMatrix(mintRowNow, 3) = CInt(txtKuantitas) * rs("JmlBarang").Value
            
'            subcurTarifHargaSatuan = sp_Take_TarifOA(rs("KdAsal").Value, rs("Harga").Value)
'            .TextMatrix(mintRowNow, 4) = subcurTarifHargaSatuan 'rs("Harga").Value
            
            strSQL = "SELECT dbo.FB_TakeTarifOA('" & mstrKdJenisPasien & "','" & mstrKdPenjaminPasien & "','" & rs("KdAsal").Value & "', " & CCur(rs("HargaBarang").Value) & ")  as HargaSatuan"
            Call msubRecFO(dbRst, strSQL)
            If dbRst.EOF = True Then subcurTarifHargaSatuan = 0 Else subcurTarifHargaSatuan = dbRst(0).Value
            .TextMatrix(mintRowNow, 4) = subcurTarifHargaSatuan
            
            .TextMatrix(mintRowNow, 5) = rs("SatuanJml").Value
            If chkDilayaniDokter.Value = 1 Then
                .TextMatrix(mintRowNow, 6) = mstrKdDokter
            Else
                .TextMatrix(mintRowNow, 6) = UserID
            End If
            .TextMatrix(mintRowNow, 7) = Format(dTglPlyn, "dd/mm/yyyy HH:mm:ss")
            .TextMatrix(mintRowNow, 8) = rs("NamaAsal").Value
            .TextMatrix(mintRowNow, 9) = strKodePelayananRS
            .Rows = .Rows + 1
            .SetFocus
        End With
        rs.MoveNext
    Next i
stepNonPaket:
'txtNamaPelayanan.Text = ""

    With fgPelayanan
        
        '2+2=5, dimatikan, karena 1. Konsep loopingnya salah(Harusnya per baris grid diloopingkan ke seluruh item listview)
        '                         2. Harus bisa input pelayanan yg sama
'        For i = 1 To .Rows - 1
'            If lvPelayanan.ListItems.Item(i).Checked = True Then
'                strKodePelayananRS = Right(lvPelayanan.ListItems(i).key, Len(lvPelayanan.ListItems(i).key) - 1)
'                If (.TextMatrix(i, 0) = strKodePelayananRS) And (.TextMatrix(i, 9) = dtpTglPeriksa.Value) Then
'                    txtNamaPelayanan.SetFocus
'                    txtNamaPelayanan.SelStart = 0
'                    txtNamaPelayanan.SelLength = Len(txtNamaPelayanan.Text)
'                    Exit Sub
'                End If
'            End If
'        Next i
        
'    blnTambahData = True
    txtNamaPelayanan = ""
'    If lvPelayanan.ListItems.Count = 50 Then Call txtNamaPelayanan_Change
'    blnTambahData = False
    
    For i = 1 To lvPelayanan.ListItems.Count
        If lvPelayanan.ListItems.Item(i).Checked = True Then
            strKodePelayananRS = Right(lvPelayanan.ListItems(i).key, Len(lvPelayanan.ListItems(i).key) - 1)
            Call msubRecFO(rsK, "SELECT CASE WHEN SUM(Harga) IS NULL THEN 0 ELSE SUM(Harga) END AS TarifJasaMedik FROM dbo.HargaKomponen WHERE KdKomponen = '08' AND KdPelayananRS = '" & strKodePelayananRS & "'")
            If rsK("TarifJasaMedik").Value > 0 And mstrKdDokter = "" Then
                MsgBox "Pelayanan " & UCase(lvPelayanan.ListItems(i).SubItems(2)) & " tidak ditambahkan, karena pelayanan tersebut wajib memilih DOKTER", vbExclamation
                GoTo SEKIP
            End If
            
            intRowNow = .Rows - 1
            .TextMatrix(intRowNow, 0) = strKodePelayananRS
            .TextMatrix(intRowNow, 1) = lvPelayanan.ListItems(i).SubItems(2)
            .TextMatrix(intRowNow, 2) = CInt(txtKuantitas.Text)
            
            subcurTarifCito = sp_Take_TarifBPT(strKodePelayananRS, strCito)
            
            .TextMatrix(intRowNow, 3) = IIf(subcurTarifBiayaSatuan = 0, 0, Format(subcurTarifBiayaSatuan, "#,###")) 'curBiaya
            .TextMatrix(intRowNow, 4) = IIf(Format(funcRoundUp(CStr(subcurTarifBiayaSatuan + subcurTarifCito)) * CInt(txtKuantitas.Text), "#,###") = 0, 0, Format(funcRoundUp(CStr(subcurTarifBiayaSatuan + subcurTarifCito)) * CInt(txtKuantitas.Text), "#,###"))
            .TextMatrix(intRowNow, 8) = subcurTarifCito
            
            .TextMatrix(intRowNow, 5) = mdTglBerlaku
            If chkDilayaniDokter.Value = 1 Then
                .TextMatrix(intRowNow, 6) = mstrKdDokter
            Else
                .TextMatrix(intRowNow, 6) = UserID
            End If
            .TextMatrix(intRowNow, 7) = strCito
            
            '2+2=5, dimatikan
'            If bolDateTgl = True Then
'                .TextMatrix(intRowNow, 9) = dtpTglPeriksa.Value
'            Else
'                '.TextMatrix(intRowNow, 9) = Now
                .TextMatrix(intRowNow, 9) = dtpTglPeriksa.Value
'            End If
            
            
            .TextMatrix(intRowNow, 10) = dcNamaLabLuar.BoundText
            If chkDelegasi.Value = vbChecked And txtDokter2.Text = "" Then
                .TextMatrix(intRowNow, 11) = ""
            ElseIf chkDelegasi.Value = vbChecked And txtDokter2.Text <> "" Then
                .TextMatrix(intRowNow, 11) = mstrKdDokter2
            End If
            
            .Rows = .Rows + 1
SEKIP:
        End If
    Next i
        .SetFocus
    End With
    
    
    '2+2=5, Pakai yang ini, supaya bisa input tindakan yg sama lebih dari satu, pelayanan yg sama detiknya ditambahkan 1
    With fgPelayanan
        For i = 1 To .Rows - 2
            For j = i + 1 To .Rows - 1
                If .TextMatrix(i, 0) = .TextMatrix(j, 0) Then
                   .TextMatrix(j, 9) = DateAdd("s", 1, .TextMatrix(i, 9))
                End If
            Next j
        Next i
    End With
    
    If chkPerawat.Value = vbChecked Then Call subLoadPelayananPerPerawat
    txtNamaPelayanan.Text = ""
    txtKuantitas.Text = 1
    fraPelayanan.Visible = False
    txtNamaPelayanan.SetFocus
    subJmlTotalPely = 0
    lvPelayanan.ListItems.Clear
    Call txtNamaPelayanan_Change
End Sub

Private Sub subLoadPelayananPerPerawat()
    With fgPerawatPerPelayanan
        For i = 1 To subJmlTotal
            .Rows = .Rows + 1
            .TextMatrix(.Rows - 1, 0) = mstrNoPen
            .TextMatrix(.Rows - 1, 1) = mstrKdRuangan
            .TextMatrix(.Rows - 1, 2) = dtpTglPeriksa.Value
            .TextMatrix(.Rows - 1, 3) = strKodePelayananRS
            .TextMatrix(.Rows - 1, 4) = Mid(subKdPemeriksa(i), 4, Len(subKdPemeriksa(i)) - 3)
            .TextMatrix(.Rows - 1, 5) = strIDPegawaiAktif
        Next
    End With

    subJmlTotal = 0
    txtNamaPerawat.BackColor = &HFFFFFF
    ReDim Preserve subKdPemeriksa(subJmlTotal)
   ' chkPerawat.Value = vbUnchecked
End Sub

Private Sub dcNamaLabLuar_KeyPress(KeyAscii As Integer)
    If keyasci = 13 Then cmdTambah.SetFocus
End Sub

Private Sub dcRuanganTujuanTindakan_Click(Area As Integer)
If KeyAscii = 13 Then txtNamaPelayanan.SetFocus
End Sub

Public Sub dgDokter_DblClick()
    Call dgDokter_KeyPress(13)
End Sub

Private Sub dgDokter_KeyPress(KeyAscii As Integer)
On Error Resume Next
If strPilihGrid = "Dokter" Then
    If KeyAscii = 13 Then
        If mintJmlDokter = 0 Then Exit Sub
        txtDokter.Text = dgDokter.Columns(1).Value
        mstrKdDokter = dgDokter.Columns(0).Value
'        If mstrKdDokter = "" Then
'            MsgBox "Pilih dulu Dokter yang akan menangani Pasien", vbCritical, "Validasi"
'            txtDokter.Text = ""
'            dgDokter.SetFocus
'            Exit Sub
'        End If
        chkDilayaniDokter.Value = 1
        fraDokter.Visible = False
        chkPerawat.SetFocus
    End If
ElseIf strPilihGrid = "Dokter2" Then
    If KeyAscii = 13 Then
        If mintJmlDokter = 0 Then Exit Sub
        txtDokter2.Text = dgDokter.Columns(1).Value
        mstrKdDokter2 = dgDokter.Columns(0).Value
        If mstrKdDokter = "" Then
            MsgBox "Pilih dulu Dokter yang akan menangani Pasien", vbCritical, "Validasi"
            txtDokter2.Text = ""
            dgDokter.SetFocus
            Exit Sub
        End If
        fraDokter.Visible = False
        chkPerawat.SetFocus
    End If
If KeyAscii = 27 Then
    fraDokter.Visible = False
End If
End If

End Sub

Private Sub dgPelayanan_DblClick()
    Call dgPelayanan_KeyPress(13)
End Sub

Private Sub dgPelayanan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If intJmlPelayanan = 0 Then Exit Sub
Dim strkd As String
        strkd = dgPelayanan.Columns(5).Value
        curBiaya = dgPelayanan.Columns(4).Value
'        curJP = dgPelayanan.Columns(6).Value
        txtNamaPelayanan.Text = dgPelayanan.Columns(1).Value
        strKodePelayananRS = strkd
        optNonPaket.Value = True
        If strKodePelayananRS = "" Then
            MsgBox "Pilih dulu tindakan pelayanan Pasien", vbCritical, "Validasi"
            txtNamaPelayanan.Text = ""
            dgPelayanan.SetFocus
            Exit Sub
        End If
        fraPelayanan.Visible = False
        txtKuantitas.SetFocus
    End If
    If KeyAscii = 27 Then
        fraPelayanan.Visible = False
    End If
End Sub

Private Sub dtpTglPeriksa_Change()
    bolDateTgl = True
    dtpTglPeriksa.MaxDate = Now
    If dtpTglPeriksa.Value < mdTglMasuk Then dtpTglPeriksa.Value = mdTglMasuk
End Sub

Private Sub dtpTglPeriksa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then chkPerawat.SetFocus
End Sub

Private Sub fgPelayanan_KeyPress(KeyAscii As Integer)
On Error GoTo hell_
txtIsi.Text = ""
If Not (KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ Or KeyAscii = 32 Or KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeySpace Or KeyAscii = Asc(".")) Then
        KeyAscii = 0
        Exit Sub
    End If
Select Case fgPelayanan.Col
    Case 2 'jml
        If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeyEscape Or KeyAscii = Asc(".")) Then Exit Sub
        txtIsi.MaxLength = 3
        Call subLoadText
        txtIsi.Text = Chr(KeyAscii)
        txtIsi.SelStart = Len(txtIsi.Text)
     Case 7 'cito
        If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeyEscape Or KeyAscii = Asc(".")) Then Exit Sub
        txtIsi.MaxLength = 1
        Call subLoadText
        txtIsi.Text = Chr(KeyAscii)
        txtIsi.SelStart = Len(txtIsi.Text)
End Select

Exit Sub
hell_:
    msubPesanError
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    Dim strCtrlKey As String
    Dim strShiftKey As String

            'If cmdSimpan.Enabled = True Then cmdSimpan_Click
            If mstrKdRuangan = "901" Then
            strCtrlKey = (Shift + vbCtrlMask)
            strShiftKey = (Shift + vbShiftMask)
            
                Select Case KeyCode
                    Case 112
                        frmCetakStrukRegistrasi.Show
                End Select
            End If
    Exit Sub

            
Exit Sub
errLoad:
    Call msubPesanError
End Sub
Public Sub PostingHutangPenjaminPasien_AU(strStatus As String)
On Error GoTo hell_
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, strStatus)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.PostingHutangPenjaminPasien_AU"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam proses update HP pasien", vbCritical, "Validasi"
        End If
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing

Exit Sub
hell_:
    msubPesanError
End Sub
Private Sub Form_Load()
On Error GoTo errLoad
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)
    If txtNamaFormPengirim.Text = "frmTransaksiPasien" Then frmTransaksiPasien.Enabled = False
    blnTambahData = False
    Call txtNamaPelayanan_Change
    
    Set rs = Nothing
    strSQL = "SELECT KdJenisTarif,JenisTarif " _
        & "FROM v_JenisTarifPasien " _
        & "WHERE NoPendaftaran='" & mstrNoPen & "'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockOptimistic
    strKdJenisTarif = rs.Fields(0).Value
    strJenisTarif = rs.Fields(1).Value
    Set rs = Nothing
    If mstrKdRuangan = "901" Then
        chkJenisPemeriksaan.Value = vbUnchecked
        chkNamaPelayanan.Value = vbChecked
    Else
        chkJenisPemeriksaan.Value = vbUnchecked
        chkNamaPelayanan.Value = vbChecked
    End If
    Call subSetGidPelayanan
    dtpTglPeriksa.Value = Now
    strCito = "0"
    
    If mstrKdRuangan = "909" Then
'        If mstrKdJenisPasien = "06" Or mstrKdJenisPasien = "05" Or mstrKdJenisPasien = "15" Then
'            optCito(0).Value = flase: strcito = "0"
'        Else
            optCito(0).Value = True: strCito = "1"
'        End If
    End If
    
    strStatusAPBD = "01"
    optNonPaket.Value = True
    Call subSetGridObatAlkes
    
    Call msubDcSource(dcNamaLabLuar, rs, "SELECT KdLaboratory, NamaLaboratory FROM ProfilLaboratoriumRujukan WHERE (KdInstalasi = '" & mstrKdInstalasi & "')")
    
    intBarang = 0
    intJmlBarang = 0
    intMaxJmlBarang = 0
    ReDim typBarang(0)
    
    subJmlTotal = 0
    Call subSetGridPerawatPerPelayanan
    Call subLoadListPemeriksa
    chkPerawat.Value = vbChecked
'    Call chkPerawat_Click
    lvPemeriksa.Visible = False
    
    subJmlTotalPely = 0
    Call txtNamaPelayanan_Change
    
    strSQLx = "Select Value from SettingGlobal where Prefix in('KdRuanganCetakMCU')"
    Call msubRecFO(rs, strSQLx)
    
    If rs(0) = mstrKdRuangan Then
        Call msubDcSource(dcRuanganTujuanTindakan, rs, "SELECT KdRuangan, NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled='1' AND KdInstalasi NOT IN ('21','19','17','14','07') ORDER BY NamaRuangan")
        chkRuanganPelayanan.Visible = True
        dcRuanganTujuanTindakan.Visible = True
    Else
        chkRuanganPelayanan.Visible = False
        dcRuanganTujuanTindakan.Visible = False
    End If
    
    'txtNamaPelayanan.SetFocus
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If txtNamaFormPengirim.Text = "frmRegistrasiRad" Then frmRegistrasiRad.Enabled = True
    If txtNamaFormPengirim.Text = "frmTransaksiPasien" Then frmTransaksiPasien.Enabled = True
    If strCetak3 = "frmRegistrasiLab" Then
        'frmRegistrasiLab.
    End If
'    frmTransaksiPasien.Enabled = True
End Sub



Private Sub fraPelayanan_DragDrop(Source As Control, x As Single, Y As Single)
    If Not (KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ Or KeyAscii = 32 Or KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeySpace Or KeyAscii = Asc(".")) Then
        KeyAscii = 0
        Exit Sub
    End If
End Sub


Private Sub lvPelayanan_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
' Sort the list
    With Me.lvPelayanan
        .SortKey = ColumnHeader.index - 1
        If .SortOrder = lvwAscending Then
            .SortOrder = lvwDescending
        Else
            .SortOrder = lvwAscending
        End If
        .Sorted = True
    End With
End Sub
Private Sub subLoadText()
Dim i As Integer
    txtIsi.Left = fgPelayanan.Left
    For i = 0 To fgPelayanan.Col - 1
        txtIsi.Left = txtIsi.Left + fgPelayanan.ColWidth(i)
    Next i
    txtIsi.Visible = True
    txtIsi.Top = fgPelayanan.Top - 7
    
    For i = 0 To fgPelayanan.Row - 1
        txtIsi.Top = txtIsi.Top + fgPelayanan.RowHeight(i)
    Next i
    
    If fgPelayanan.TopRow > 1 Then
        txtIsi.Top = txtIsi.Top - ((fgPelayanan.TopRow - 1) * fgPelayanan.RowHeight(1))
    End If
    
    txtIsi.Width = fgPelayanan.ColWidth(fgPelayanan.Col)
'    txtIsi.Height = fgData.RowHeight(fgData.Row)
    
    txtIsi.Visible = True
    txtIsi.SelStart = Len(txtIsi.Text)
    txtIsi.SetFocus
End Sub
Private Sub lvPelayanan_ItemCheck(ByVal Item As MSComctlLib.ListItem)
'Dim i As Long
'    If lvPelayanan.ListItems(Item.Key).Selected = True Then
'        lvPelayanan.ListItems(Item.Key).ForeColor = vbBlue
'        lvPelayanan.ListItems(Item.Key).Bold = True
'
'
'    Else
'        lvPelayanan.ListItems(Item.Key).ForeColor = vbBlack
'        lvPelayanan.ListItems(Item.Key).Bold = False
'        lvPelayanan.ListItems(Item.Key).Bold = False
'    End If

Dim blnSelected As Boolean
On Error Resume Next
    If Item.Checked = True Then
        subJmlTotalPely = subJmlTotalPely + 1
        ReDim Preserve strKdPelayanan(subJmlTotalPely)
        strKdPelayanan(subJmlTotalPely) = Item.key
    Else
        blnSelected = False
        For i = 1 To subJmlTotal
            If strKdPelayanan(i) = Item.key Then blnSelected = True
            If blnSelected = True Then
                If i = subJmlTotalPely Then
                    strKdPelayanan(i) = ""
                Else
                    strKdPelayanan(i) = strKdPelayanan(i + 1)
                End If
            End If
        Next i
        subJmlTotalPely = subJmlTotalPely - 1
    End If
    
'cmdTambah_Click
End Sub


Private Sub lvPelayanan_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
    Case 13
        For i = 1 To lvPelayanan.ListItems.Count
            If lvPelayanan.ListItems(i).Selected = True Then
                lvPelayanan.ListItems(i).Checked = True
            End If
        Next i
    Case 8
        For i = 1 To lvPelayanan.ListItems.Count
            If lvPelayanan.ListItems(i).Selected = True Then
                lvPelayanan.ListItems(i).Checked = False
            End If
        Next i
End Select
End Sub

Private Sub lvPemeriksa_DblClick()
    Call lvPemeriksa_KeyPress(13)
End Sub

Private Sub lvPemeriksa_ItemCheck(ByVal Item As MSComctlLib.ListItem)
Dim blnSelected As Boolean
On Error Resume Next
    If Item.Checked = True Then
        subJmlTotal = subJmlTotal + 1
        ReDim Preserve subKdPemeriksa(subJmlTotal)
        subKdPemeriksa(subJmlTotal) = Item.key
    Else
        blnSelected = False
        For i = 1 To subJmlTotal
            If subKdPemeriksa(i) = Item.key Then blnSelected = True
            If blnSelected = True Then
                If i = subJmlTotal Then
                    subKdPemeriksa(i) = ""
                Else
                    subKdPemeriksa(i) = subKdPemeriksa(i + 1)
                End If
            End If
        Next i
        subJmlTotal = subJmlTotal - 1
    End If
    
    If subJmlTotal = 0 Then
        txtNamaPerawat.BackColor = &HFFFFFF
         chkPerawat.Caption = "Paramedis"
    Else
        txtNamaPerawat.BackColor = &HC0FFFF
        chkPerawat.Caption = "Paramedis (" & subJmlTotal & " org )"
    End If
End Sub

Private Sub lvPemeriksa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then lvPemeriksa.Visible = False: txtNamaPerawat.SetFocus
End Sub

Private Sub optCito_Click(index As Integer)
    If index = 0 Then
        strCito = "1"
    Else
        strCito = "0"
    End If
'    Call txtNamaPelayanan_Change
End Sub

Private Sub optCito_KeyPress(index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
        If chkAPBD.Enabled = True Then
            chkAPBD.SetFocus
        Else
            txtNamaPelayanan.SetFocus
        End If
    End If
End Sub

Private Sub optNonPaket_Click()
'    fradoa.Visible = False
    fraButton.Enabled = True
End Sub

Private Sub optNonPaket_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then chkLabLuar.SetFocus
End Sub

Private Sub optPaket_Click()
    strSQL = "SELECT * FROM PaketLayanan WHERE KdPelayananRS='" & strKodePelayananRS _
        & "'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount = 0 Then
        MsgBox "Tidak ada paket untuk pelayanan yang dipilih", vbCritical, "Validasi"
'        fradoa.Visible = False
        optNonPaket.SetFocus
    Else
'        fradoa.Visible = True
    End If
    fraButton.Enabled = True
End Sub

Private Sub optPaket_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then chkLabLuar.SetFocus
End Sub


Private Sub StatusBar2_PanelClick(ByVal Panel As MSComctlLib.Panel)
   On Error Resume Next
    If cmdSimpan.Enabled = True Then Exit Sub
        frmCetakStrukRegistrasi.Show
    
End Sub

Private Sub txtDokter_Change()
    strPilihGrid = "Dokter"
    mstrFilterDokter = "WHERE NamaDokter like '%" & txtDokter.Text & "%'"
    mstrKdDokter = ""
    fraDokter.Visible = True
    Call subLoadDokter
End Sub

Private Sub txtDokter_KeyPress(KeyAscii As Integer)
'On Error GoTo hell
    If KeyAscii = 13 Then
        If mintJmlDokter = 0 Then Exit Sub
        If fraDokter.Visible = True Then
            dgDokter.SetFocus
        Else
            chkPerawat.SetFocus
        End If
    End If
    If KeyAscii = 27 Then
        fraDokter.Visible = False
    End If
'hell:
End Sub

Private Sub txtDokter2_Change()
    strPilihGrid = "Dokter2"
    fraDokter.Visible = True
    Call subLoadDokter2
End Sub

Private Sub txtIsi_KeyPress(KeyAscii As Integer)
On Error GoTo hell_
If KeyAscii = 13 Then

 txtIsi.Visible = False
Select Case fgPelayanan.Col
    Case 2
        fgPelayanan.TextMatrix(fgPelayanan.Row, 2) = txtIsi.Text
        If fgPelayanan.TextMatrix(fgPelayanan.Row, 2) = "" Then fgPelayanan.TextMatrix(fgPelayanan.Row, 2) = 1
        fgPelayanan.TextMatrix(fgPelayanan.Row, 4) = fgPelayanan.TextMatrix(fgPelayanan.Row, 2) * fgPelayanan.TextMatrix(fgPelayanan.Row, 3)
        fgPelayanan.SetFocus
        fgPelayanan.Col = 7
    Case 7
        fgPelayanan.TextMatrix(fgPelayanan.Row, 7) = txtIsi.Text
        subcurTarifCito = sp_Take_TarifBPT(fgPelayanan.TextMatrix(fgPelayanan.Row, 0), fgPelayanan.TextMatrix(fgPelayanan.Row, 7))
        fgPelayanan.TextMatrix(fgPelayanan.Row, 8) = Format(subcurTarifCito, "#,##")
End Select

End If
Exit Sub
hell_:
    msubPesanError
End Sub

Private Sub txtIsi_LostFocus()
    txtIsi.Visible = False
End Sub

Private Sub txtKuantitas_Change()
    If txtKuantitas.Text = "" Or txtKuantitas.Text = 0 Then txtKuantitas.Text = 1
End Sub



Private Sub txtKuantitas_GotFocus()
    txtKuantitas.SelStart = 0
    txtKuantitas.SelLength = Len(txtKuantitas.Text)
    
End Sub

Private Sub txtKuantitas_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then optNonPaket.SetFocus
End Sub

Private Sub txtKuantitas_LostFocus()
    If txtKuantitas.Text = "" Then txtKuantitas.Text = 1: Exit Sub
    If txtKuantitas.Text = 0 Then txtKuantitas.Text = 1
      
End Sub

Private Sub txtNamaPel_Change()
    
                
    strSQL5 = "Select * From VerifikasiTagihan Where Nopendaftaran = '" & mstrNoPen & "'"
    Call msubRecFO(rsE, strSQL5)
    If rsE.EOF = False Then
        MsgBox "Tagihan sudah diverifikasi!. Tidak boleh ditambah tindakan", vbExclamation, "Validasi"
        Exit Sub
    End If

    If chkJenisPemeriksaan.Value = vbChecked And chkNamaPelayanan.Value = vbChecked Then
        strFilterPelayanan = "WHERE  JenisPemeriksaan like '" & txtNamaPelayanan.Text & "%' and [Nama Pelayanan] like '" & txtNamaPel.Text _
            & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
            & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
        strKodePelayananRS = ""
        Call subLoadListPelayananJenisPemeriksaan(strFilterPelayanan)
    ElseIf chkJenisPemeriksaan.Value = False And chkNamaPelayanan.Value = vbChecked Then
        strFilterPelayanan = "WHERE [Nama Pelayanan] like '" & txtNamaPel.Text _
            & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
            & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
        strKodePelayananRS = ""
        Call subLoadListPelayanan(strFilterPelayanan)
    End If
End Sub

Private Sub txtNamaPelayanan_Change()
On Error GoTo errLoad

            
    strSQL5 = "Select * From VerifikasiTagihan Where Nopendaftaran = '" & mstrNoPen & "'"
    Call msubRecFO(rsE, strSQL5)
    If rsE.EOF = False Then
        MsgBox "Tagihan sudah diverifikasi. Tidak boleh ditambah tindakan", vbExclamation, "Validasi"
        Exit Sub
    End If

    If chkRuanganPelayanan.Value = vbUnchecked Then
        If chkJenisPemeriksaan.Value = vbChecked Then
            strFilterPelayanan = "WHERE  [Jenis Pelayanan] like '%" & txtNamaPelayanan.Text _
                & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
            strKodePelayananRS = ""
            Call subLoadListPelayananJenisPemeriksaan(strFilterPelayanan)
        ElseIf chkNamaPelayanan.Value = vbChecked Then
            strFilterPelayanan = "WHERE [Nama Pelayanan] like '%" & txtNamaPelayanan.Text _
                & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
            strKodePelayananRS = ""
            Call subLoadListPelayanan(strFilterPelayanan)
        End If
    Else
        If chkJenisPemeriksaan.Value = vbChecked Then
            strFilterPelayanan = "WHERE  [Jenis Pelayanan] like '%" & txtNamaPelayanan.Text _
                & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                & "' AND KdRuangan='" & dcRuanganTujuanTindakan.BoundText & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
            strKodePelayananRS = ""
            Call subLoadListPelayananJenisPemeriksaan(strFilterPelayanan)
        ElseIf chkNamaPelayanan.Value = vbChecked Then
            strFilterPelayanan = "WHERE [Nama Pelayanan] like '%" & txtNamaPelayanan.Text _
                & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                & "' AND KdRuangan='" & dcRuanganTujuanTindakan.BoundText & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
            strKodePelayananRS = ""
            Call subLoadListPelayanan(strFilterPelayanan)
        End If
    End If
    Exit Sub
errLoad:
        Call msubPesanError
End Sub

Private Sub txtNamaPelayanan_GotFocus()
'  Call subCursorPos(txtNamaPelayanan, "GOT")
End Sub
Private Sub txtNamaPelayanan_KeyPress(KeyAscii As Integer)
On Error GoTo hell
    If KeyAscii = 13 Then lvPelayanan.SetFocus

hell:
End Sub
'untuk meload data dokter di grid
Private Sub subLoadDokter()
'    On Error Resume Next
    If chkDokter.Value = vbChecked Then
        strSQL = "SELECT KodeDokter AS [Kode Dokter],NamaDokter AS [Nama Dokter],JK,Jabatan FROM V_DaftarDokter where kdruanganKerja = '" & mstrKdRuangan & "' "
        Set rs = Nothing
        rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Else
        strSQL = "SELECT KodeDokter AS [Kode Dokter],NamaDokter AS [Nama Dokter],JK,Jabatan FROM V_DaftarDokter " & mstrFilterDokter
        Set rs = Nothing
        rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    End If
    mintJmlDokter = rs.RecordCount
    With dgDokter
        Set .DataSource = rs
        .Columns(0).Width = 1200
        .Columns(1).Width = 3000
        .Columns(2).Width = 0
        .Columns(3).Width = 3000
    End With
    fraDokter.Left = 0
    fraDokter.Top = 1920
End Sub
'untuk meload data pelayanan di grid
Private Sub subLoadPelayanan()
    On Error Resume Next
    strSQL = "SELECT [Jenis Pelayanan],[Nama Pelayanan],Kelas,JenisTarif,Tarif,KdPelayananRS FROM V_TarifPelayananTindakan " & strFilterPelayanan '& mstrFilterKu
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    intJmlPelayanan = rs.RecordCount
    With dgPelayanan
        Set .DataSource = rs
        .Columns(0).Width = 2100
        .Columns(1).Width = 3900
        .Columns(2).Width = 1000
        .Columns(3).Width = 1100
        .Columns(4).Width = 900
        .Columns(4).Alignment = dbgRight
        .Columns(5).Width = 0
'        .Columns(6).Width = 0
    End With
    fraPelayanan.Left = 0
    fraPelayanan.Top = 3240
End Sub

'Store procedure untuk mengisi biaya pelayanan pasien
'-----------------------**--Yang ditambah--**-----------------------
Private Function sp_BiayaPelayanan(ByVal adoCommand As ADODB.Command, strKdPelayananRS As String, curTarif As Currency, intJmlPel As Integer, dtTanggalPelayanan As Date, strkodedokter As String, strStatusCITO As String, f_TarifCito As Currency, f_KdLabLuar As String) As Boolean
On Error GoTo errLoad
    sp_BiayaPelayanan = True
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, IIf(dcRuanganTujuanTindakan.BoundText = "", mstrKdRuangan, dcRuanganTujuanTindakan.BoundText))
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, strKdPelayananRS)
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, mstrKdKelas)
        .Parameters.Append .CreateParameter("StatusCITO", adChar, adParamInput, 1, strStatusCITO)
        .Parameters.Append .CreateParameter("Tarif", adInteger, adParamInput, , curTarif)
        .Parameters.Append .CreateParameter("JmlPelayanan", adInteger, adParamInput, , intJmlPel)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(dtTanggalPelayanan, "yyyy/MM/dd HH:mm:ss"))
       
        .Parameters.Append .CreateParameter("NoLab_Rad", adChar, adParamInput, 10, mstrNoLab)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strkodedokter)
        .Parameters.Append .CreateParameter("StatusAPBD", adChar, adParamInput, 2, strStatusAPBD)
        .Parameters.Append .CreateParameter("KdJenisTarif", adChar, adParamInput, 2, strKdJenisTarif)
        .Parameters.Append .CreateParameter("TarifCito", adInteger, adParamInput, , f_TarifCito)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("IdPegawai2", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("KdLaboratory", adChar, adParamInput, 3, IIf(f_KdLabLuar = "", Null, f_KdLabLuar))
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_BiayaPelayananPenunjangM"
        .CommandType = adCmdStoredProc
        .Execute

'-----------------------**--Yang ditambah--**-----------------------
'        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
'            MsgBox "Ada Kesalahan dalam Penyimpanan Biaya Pelayanan Pasien", vbCritical, "Validasi"
'            Call deleteADOCommandParameters(adoCommand)
'            Set adoCommand = Nothing
'            sp_BiayaPelayanan = False
'            GoTo errload
'        End If
'        Call deleteADOCommandParameters(adoCommand)
'        Set adoCommand = Nothing
    End With
'-----------------------**--Yang ditambah--**-----------------------
Exit Function
errLoad:
    sp_BiayaPelayanan = False
    msubPesanError
End Function

'Store procedure untuk menghapus biaya pelayanan pasien yang gagal disimpan
Private Sub sp_DelBiayaPelayananCek(varKdPelayananRS As String, varTglPelayanan As Date)
Dim adoCek As ADODB.Command
    Set adoCek = New ADODB.Command
    With adoCek
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, varKdPelayananRS)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(varTglPelayanan, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_BiayaPelayananNew"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penghapusan Biaya Pelayanan Pasien", vbCritical, "Validasi"
        Else
'            MsgBox "Pemasukan Biaya Pelayanan Pasien sukses", vbExclamation, "Validasi"
            Call Add_HistoryLoginActivity("Delete_BiayaPelayananNew")
        End If
        Call deleteADOCommandParameters(adoCek)
        Set adoCek = Nothing
    End With
    Exit Sub
End Sub

'simpan data perawat
Private Function sp_PetugasPemeriksaBP(F_dtTanggalPelayanan As Date, F_strKodePelayanan As String, F_StrIdPerawat As String, F_IdUser As String) As Boolean
On Error GoTo errLoad

    sp_PetugasPemeriksaBP = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(F_dtTanggalPelayanan, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, F_strKodePelayanan)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, F_StrIdPerawat)  'kode perawat
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, F_IdUser)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_PetugasPemeriksaBP"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data petugas pemeriksa BP", vbExclamation, "Validasi"
            sp_PetugasPemeriksaBP = True
        
        End If
    
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With

Exit Function
errLoad:
    Call msubPesanError
    sp_PetugasPemeriksaBP = False
End Function


'untuk set grid pelayanan
Private Sub subSetGidPelayanan()
    With fgPelayanan
        .Clear
        .Rows = 2
        .Cols = 12
        .TextMatrix(0, 0) = "Kode Pelayanan"
        .TextMatrix(0, 1) = "Nama Pelayanan"
        .TextMatrix(0, 2) = "Jumlah"
        .TextMatrix(0, 3) = "Biaya Satuan"
        .TextMatrix(0, 4) = "Biaya Total"
        .TextMatrix(0, 5) = "Tgl Berlaku"
        .TextMatrix(0, 6) = "Kode Dokter"
        .TextMatrix(0, 7) = "Cito[0/1]"
        .TextMatrix(0, 8) = "Biaya CITO"
        .TextMatrix(0, 9) = "Tanggal Pelayanan"
        .TextMatrix(0, 10) = "KodeLabLuar"
        .TextMatrix(0, 11) = "DokterDelegasi"
        
        .ColWidth(0) = 0
        .ColWidth(1) = 5500
        .ColWidth(2) = 1000
        .ColWidth(3) = 1400
        .ColWidth(4) = 1400
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 900
        .ColWidth(8) = 1500
        .ColWidth(9) = 0
        .ColWidth(10) = 0
        .ColWidth(11) = 0
    End With
End Sub

'untuk set grid obat alkes
Private Sub subSetGridObatAlkes()
    With fgDOA
        .Clear
        .Rows = 2
        .Cols = 10
        .TextMatrix(0, 0) = "Kode Barang"
        .TextMatrix(0, 1) = "Nama Barang"
        .TextMatrix(0, 2) = "Kode Asal"
        .TextMatrix(0, 3) = "Jumlah"
        .TextMatrix(0, 4) = "Harga Satuan"
        .TextMatrix(0, 5) = "Satuan"
        .TextMatrix(0, 6) = "Kode Dokter"
        .TextMatrix(0, 7) = "tgl Pelayanan"
        .TextMatrix(0, 8) = "Asal Barang"
        .TextMatrix(0, 9) = "KdPelayananRS"
        .ColWidth(0) = 0
        .ColWidth(1) = 4700
        .ColWidth(2) = 0
        .ColWidth(3) = 1500
        .ColWidth(4) = 1500
        .ColWidth(5) = 1500
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 1500
        .ColWidth(9) = 0
    End With
End Sub

'untuk cek validasi
Private Function funcCekValidasi() As Boolean
'    If  = "" Then
'        MsgBox "Pilihan Pelayanan Pasien Harus Diisi", vbCritical, "Validasi"
'        funcCekValidasi = False
'        txtNamaPelayanan.SetFocus
'        Exit Function
'    End If
    If fgPelayanan.TextMatrix(1, 0) = "" Then
        MsgBox "Pilihan Pelayanan Pasien Harus Diisi", vbCritical, "Validasi"
        funcCekValidasi = False
        txtNamaPelayanan.SetFocus
        Exit Function
    End If
    funcCekValidasi = True
End Function

'untuk enable/disable button reg
Private Sub subEnableButtonReg(blnStatus As Boolean)
'    fraPDokter.Enabled = blnStatus
'    fraPPelayanan.Enabled = blnStatus
''    fraButton.Enabled = blnStatus
'    fgPelayanan.Enabled = blnStatus
'    fgDOA.Enabled = blnStatus
    cmdSimpan.Enabled = blnStatus
    cmdTambah.Enabled = blnStatus
    cmdHapus.Enabled = blnStatus
End Sub

'untuk mengecek stok barang
'-----------------------**--Yang ditambah--**-----------------------
Private Function funcCekStokBarang(intBarang As Integer, strSatuanJml As String, intJml As Integer) As Boolean
    If strSatuanJml = "S" Then
        'paket layanan memakai satuan besar
        If (intJml * typBarang(intBarang).intJmlTerkecil) > _
        typBarang(intBarang).intJmlTempTotal Then
            MsgBox "Stok Barang '" & typBarang(intBarang).strNamaBarang & "' Tidak Cukup !", vbCritical, "Validasi"
            funcCekStokBarang = False
            Exit Function
        Else
            typBarang(intBarang).intJmlTempTotal = typBarang(intBarang).intJmlTempTotal - (intJml * typBarang(intBarang).intJmlTerkecil)
        End If
    Else
        If intJml > typBarang(intBarang).intJmlTempTotal Then
            MsgBox "Stok Barang '" & typBarang(intBarang).strNamaBarang & "' Tidak Cukup !", vbCritical, "Validasi"
            funcCekStokBarang = False
            Exit Function
        Else
            typBarang(intBarang).intJmlTempTotal = typBarang(intBarang).intJmlTempTotal - intJml
        End If
    End If
    funcCekStokBarang = True
End Function

Private Sub txtNamaPelayanan_LostFocus()
'    Call subCursorPos(txtNamaPelayanan, "Lost")
End Sub

'-----------------------**--Yang ditambah--**-----------------------
Private Sub txtNamaPerawat_Change()
On Error GoTo errLoad

    Call subLoadListPemeriksa("where [Nama Pemeriksa] LIKE '%" & txtNamaPerawat.Text & "%'")
    lvPemeriksa.Visible = True

Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtNamaPerawat_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyDown
            If lvPemeriksa.Visible = True Then If lvPemeriksa.ListItems.Count > 0 Then lvPemeriksa.SetFocus
        Case vbKeyEscape
            lvPemeriksa.Visible = False
    End Select
End Sub

Private Sub txtNamaPerawat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If lvPemeriksa.Visible = True Then
            lvPemeriksa.SetFocus
        Else
            optCito(1).SetFocus
        End If
    End If
End Sub

Private Sub subSetGridPerawatPerPelayanan()
    With fgPerawatPerPelayanan
        .Cols = 6
        .Rows = 1
        
        .MergeCells = flexMergeFree
        
        .TextMatrix(0, 0) = "NoPendaftaran"
        .TextMatrix(0, 1) = "Kode Ruangan"
        .TextMatrix(0, 2) = "Tgl Pelayanan"
        .TextMatrix(0, 3) = "Kode Pelayanan"
        .TextMatrix(0, 4) = "IdPegawai"
        .TextMatrix(0, 5) = "IdUser"
    
    End With
End Sub

Private Sub subLoadListPemeriksa(Optional strKriteria As String)
Dim strKey As String
    
    strSQL = "select * from v_daftarpemeriksapasien " & strKriteria & " order by [Nama Pemeriksa]"
    Call msubRecFO(rs, strSQL)
    
    With lvPemeriksa
        .ListItems.Clear
        For i = 0 To rs.RecordCount - 1
            strKey = "key" & rs(0).Value
            .ListItems.Add , strKey, rs(1).Value
            rs.MoveNext
        Next
    
        .Top = fraPDokter.Top + txtNamaPerawat.Top + txtNamaPerawat.Height
        .Left = fraPDokter.Left + txtNamaPerawat.Left
        .Height = 1815
        .ColumnHeaders.Item(1).Width = lvPemeriksa.Width - 500
        
        If subJmlTotal = 0 Then Exit Sub
        For i = 1 To .ListItems.Count
            For j = 1 To subJmlTotal
                If .ListItems(i).key = subKdPemeriksa(j) Then .ListItems(i).Checked = True
            Next j
        Next i
    End With
End Sub

Private Sub subLoadListPelayanan(Optional strKriteria As String)
Dim strKey As String
Dim i As Integer

   
    
    'strSQL = "SELECT [Jenis Pelayanan],[Nama Pelayanan],Kelas,JenisTarif,Tarif,KdPelayananRS FROM V_TarifPelayananTindakan " & strFilterPelayanan '& mstrFilterKu
'    If blnTambahData = False Then
'        strSQL = "select top 50 * from V_TarifPelayananTindakan " & strFilterPelayanan & " "
'    Else
        strSQL = "select * from V_TarifPelayananTindakan " & strFilterPelayanan & " "
'    End If
    
    Call msubRecFO(rs, strSQL)
'    lvPelayanan.ListItems.Clear
    If rs.EOF = True Then
        Call msubRecFO(rs, "SELECT DISTINCT DetailJenisJasaPelayanan.KdJenisTarif , JenisTarif.JenisTarif FROM DetailKelasPelayanan INNER JOIN DetailJenisJasaPelayanan ON DetailKelasPelayanan.KdDetailJenisJasaPelayanan = DetailJenisJasaPelayanan.KdDetailJenisJasaPelayanan INNER JOIN JenisTarif ON DetailJenisJasaPelayanan.KdJenisTarif = JenisTarif.KdJenisTarif WHERE (DetailKelasPelayanan.KdKelas IN (SELECT KdKelas FROM KelasRuangan WHERE (KdRuangan = '" & mstrKdRuangan & "')))")
        strKdJenisTarif = rs("KdJenisTarif").Value
        strJenisTarif = rs("JenisTarif").Value
        If chkRuanganPelayanan.Value = vbUnchecked Then
            If chkJenisPemeriksaan.Value = vbChecked Then
                strFilterPelayanan = "WHERE  [Jenis Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            ElseIf chkNamaPelayanan.Value = vbChecked Then
                strFilterPelayanan = "WHERE [Nama Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            End If
        Else
            If chkJenisPemeriksaan.Value = vbChecked Then
                strFilterPelayanan = "WHERE  [Jenis Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & dcRuanganTujuanTindakan.BoundText & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            ElseIf chkNamaPelayanan.Value = vbChecked Then
                strFilterPelayanan = "WHERE [Nama Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & dcRuanganTujuanTindakan.BoundText & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            End If
        End If
'        If blnTambahData = False Then
'            strSQL = "select top 50 * from V_TarifPelayananTindakan " & strFilterPelayanan & " "
'        Else
            strSQL = "select * from V_TarifPelayananTindakan " & strFilterPelayanan & " "
'        End If
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then Exit Sub
    End If
    
    With lvPelayanan
        .ListItems.Clear
        For i = 1 To rs.RecordCount '
            .ListItems.Add , "A" & rs.Fields("KdPelayananRS").Value, rs.Fields("KdPelayananRS").Value
            .ListItems(i).ListSubItems.Add , , rs.Fields("Jenis Pelayanan").Value
            .ListItems(i).ListSubItems.Add , , rs.Fields("Nama Pelayanan").Value
            .ListItems(i).ListSubItems.Add , , Format(rs.Fields("Tarif").Value, "#,##")
        rs.MoveNext
        Next
        
        If subJmlTotalPely = 0 Then Exit Sub
        For i = 1 To .ListItems.Count
            For j = 1 To subJmlTotalPely
                If .ListItems(i).key = strKdPelayanan(j) Then .ListItems(i).Checked = True
            Next j
        Next i

        
'        With lvPemeriksa
'        .ListItems.Clear
'        For i = 0 To rs.RecordCount - 1
'            strKey = "key" & rs(0).Value
'            .ListItems.Add , strKey, rs(1).Value
'            rs.MoveNext
'        Next
'
'        .Top = fraPDokter.Top + txtNamaPerawat.Top + txtNamaPerawat.Height
'        .Left = fraPDokter.Left + txtNamaPerawat.Left
'        .Height = 1815
'        .ColumnHeaders.Item(1).Width = lvPemeriksa.Width - 500
'
'        If subJmlTotal = 0 Then Exit Sub
'        For i = 1 To .ListItems.Count
'            For j = 1 To subJmlTotal
'                If .ListItems(i).Key = subKdPemeriksa(j) Then .ListItems(i).Checked = True
'            Next j
'        Next i
'    End With
    
        
        
        
    End With
End Sub
Private Function sp_Take_TarifBPT(f_KdPelayanan As String, f_Cito As String) As Currency
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, f_KdPelayanan)
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, mstrKdKelas)
        .Parameters.Append .CreateParameter("KdJenisTarif", adChar, adParamInput, 2, strKdJenisTarif)
        .Parameters.Append .CreateParameter("TarifCito", adCurrency, adParamOutput, , Null)
        .Parameters.Append .CreateParameter("TarifTotal", adCurrency, adParamOutput, , Null)
        .Parameters.Append .CreateParameter("StatusCito", adChar, adParamInput, 1, IIf(f_Cito = 1, "Y", "T"))
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, IIf(chkDilayaniDokter.Value = vbChecked, mstrKdDokter, Null))
        .Parameters.Append .CreateParameter("IdDokter2", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("IdDokter3", adChar, adParamInput, 10, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Take_TarifBPT"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam Pengambilan biaya tarif", vbExclamation, "Validasi"
            sp_Take_TarifBPT = 0
            subcurTarifBiayaSatuan = 0
        Else
            sp_Take_TarifBPT = .Parameters("TarifCito").Value
            subcurTarifBiayaSatuan = .Parameters("TarifTotal").Value
            Call Add_HistoryLoginActivity("Take_TarifBPT")
        End If
    
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
End Function

Private Function sp_Take_TarifOA(f_KdAsal As String, f_HargaSatuan As Currency) As Currency
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdAsal", adChar, adParamInput, 6, f_KdAsal)
        .Parameters.Append .CreateParameter("HargaSatuan", adCurrency, adParamInput, , CCur(f_HargaSatuan))
        .Parameters.Append .CreateParameter("TarifTotal", adCurrency, adParamOutput, , Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Take_TarifOA"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam Pengambilan biaya tarif", vbExclamation, "Validasi"
            sp_Take_TarifOA = 0
        Else
            sp_Take_TarifOA = .Parameters("TarifTotal").Value
            Call Add_HistoryLoginActivity("Take_TarifOA")
        End If
    
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
End Function

Private Sub subLoadListPelayananJenisPemeriksaan(Optional strKriteria As String)
Dim strKey As String
Dim i As Integer

   
'    If blnTambahData = False Then
'        strSQL = "SELECT top 50 [Jenis Pelayanan],[Nama Pelayanan],Kelas,JenisTarif,Tarif,KdPelayananRS FROM V_TarifPelayananTindakan " & strFilterPelayanan '& mstrFilterKu
'    Else
        strSQL = "SELECT [Jenis Pelayanan],[Nama Pelayanan],Kelas,JenisTarif,Tarif,KdPelayananRS FROM V_TarifPelayananTindakan " & strFilterPelayanan '& mstrFilterKu
'    End If
    'strSQL = "select * from V_PelayananTindakanToConvertPemeriksaan " & strFilterPelayanan & " "
    Call msubRecFO(rs, strSQL)
'    lvPelayanan.ListItems.Clear
    If rs.EOF = True Then
        Call msubRecFO(rs, "SELECT DISTINCT DetailJenisJasaPelayanan.KdJenisTarif , JenisTarif.JenisTarif FROM DetailKelasPelayanan INNER JOIN DetailJenisJasaPelayanan ON DetailKelasPelayanan.KdDetailJenisJasaPelayanan = DetailJenisJasaPelayanan.KdDetailJenisJasaPelayanan INNER JOIN JenisTarif ON DetailJenisJasaPelayanan.KdJenisTarif = JenisTarif.KdJenisTarif WHERE (DetailKelasPelayanan.KdKelas IN (SELECT KdKelas FROM KelasRuangan WHERE (KdRuangan = '" & mstrKdRuangan & "')))")
        strKdJenisTarif = rs("KdJenisTarif").Value
        strJenisTarif = rs("JenisTarif").Value
        If chkRuanganPelayanan.Value = vbUnchecked Then
            If chkJenisPemeriksaan.Value = vbChecked Then
                strFilterPelayanan = "WHERE  [Jenis Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            ElseIf chkNamaPelayanan.Value = vbChecked Then
                strFilterPelayanan = "WHERE [Nama Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & mstrKdRuangan & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            End If
        Else
            If chkJenisPemeriksaan.Value = vbChecked Then
                strFilterPelayanan = "WHERE  [Jenis Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & dcRuanganTujuanTindakan.BoundText & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            ElseIf chkNamaPelayanan.Value = vbChecked Then
                strFilterPelayanan = "WHERE [Nama Pelayanan] like '%" & txtNamaPelayanan.Text _
                    & "%' AND KdKelas='" & mstrKdKelas & "' AND KdJenisTarif='" & strKdJenisTarif _
                    & "' AND KdRuangan='" & dcRuanganTujuanTindakan.BoundText & "'order by [Nama Pelayanan],[Jenis Pelayanan] "
                strKodePelayananRS = ""
            End If
        End If
'        If blnTambahData = False Then
'            strSQL = "SELECT top 50 [Jenis Pelayanan],[Nama Pelayanan],Kelas,JenisTarif,Tarif,KdPelayananRS FROM V_TarifPelayananTindakan " & strFilterPelayanan '& mstrFilterKu
'        Else
            strSQL = "SELECT [Jenis Pelayanan],[Nama Pelayanan],Kelas,JenisTarif,Tarif,KdPelayananRS FROM V_TarifPelayananTindakan " & strFilterPelayanan '& mstrFilterKu
'        End If
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then Exit Sub
    End If
    
    With lvPelayanan
        .ListItems.Clear
        For i = 1 To rs.RecordCount '
            .ListItems.Add , "A" & rs.Fields("KdPelayananRS").Value, rs.Fields("KdPelayananRS").Value
            .ListItems(i).ListSubItems.Add , , rs.Fields("Jenis Pelayanan").Value
            .ListItems(i).ListSubItems.Add , , rs.Fields("Nama Pelayanan").Value
            .ListItems(i).ListSubItems.Add , , Format(rs.Fields("Tarif").Value, "#,##")
        rs.MoveNext
        Next
        
        If subJmlTotalPely = 0 Then Exit Sub
        For i = 1 To .ListItems.Count
            For j = 1 To subJmlTotalPely
                If .ListItems(i).key = strKdPelayanan(j) Then .ListItems(i).Checked = True
            Next j
        Next i
    End With
End Sub
