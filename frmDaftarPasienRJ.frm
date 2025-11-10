VERSION 5.00
Object = "{6BF52A50-394A-11D3-B153-00C04F79FAA6}#1.0#0"; "wmp.dll"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmDaftarPasienRJ 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8145
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   19095
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDaftarPasienRJ.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8145
   ScaleWidth      =   19095
   Begin VB.Frame fraEresep 
      Caption         =   "Order E - Resep Pasien"
      Height          =   4095
      Left            =   480
      TabIndex        =   98
      Top             =   -2400
      Visible         =   0   'False
      Width           =   8655
      Begin MSDataGridLib.DataGrid dgOrderResep 
         Height          =   3015
         Left            =   120
         TabIndex        =   103
         Top             =   360
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   5318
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
      Begin VB.CommandButton cmdTutupEresep 
         Appearance      =   0  'Flat
         Caption         =   "Tutup"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   5520
         TabIndex        =   102
         Top             =   3480
         Width           =   1695
      End
      Begin VB.CommandButton cmdTambah 
         Appearance      =   0  'Flat
         Caption         =   "Tambah"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   3720
         TabIndex        =   101
         Top             =   3480
         Width           =   1695
      End
      Begin VB.CommandButton cmdDelete 
         Appearance      =   0  'Flat
         Caption         =   "Delete"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1920
         TabIndex        =   100
         Top             =   3480
         Width           =   1695
      End
      Begin VB.CommandButton cmdViewUbah 
         Appearance      =   0  'Flat
         Caption         =   "View/Ubah"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   120
         TabIndex        =   99
         Top             =   3480
         Width           =   1695
      End
   End
   Begin VB.Frame fmStatusRincian 
      Caption         =   "Status Rincian:"
      Height          =   1695
      Left            =   7080
      TabIndex        =   90
      Top             =   3480
      Visible         =   0   'False
      Width           =   4695
      Begin VB.CommandButton cmdBatalR 
         Caption         =   "Batal"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   3480
         TabIndex        =   95
         Top             =   1080
         Width           =   975
      End
      Begin VB.CommandButton cmdLanjutkanR 
         Caption         =   "Lanjutkan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   2400
         TabIndex        =   94
         Top             =   1080
         Width           =   975
      End
      Begin VB.OptionButton optSudahR 
         Caption         =   "Sudah Bayar"
         Height          =   375
         Left            =   3120
         TabIndex        =   93
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton optBelumR 
         Caption         =   "Belum Bayar"
         Height          =   375
         Left            =   1560
         TabIndex        =   92
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton optSemuaR 
         Caption         =   "Semua"
         Height          =   375
         Left            =   360
         TabIndex        =   91
         Top             =   360
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         X1              =   360
         X2              =   4440
         Y1              =   840
         Y2              =   840
      End
   End
   Begin MSWinsockLib.Winsock ws1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Frame fraDokterP 
      Caption         =   "w"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5655
      Left            =   2040
      TabIndex        =   32
      Top             =   1680
      Visible         =   0   'False
      Width           =   12615
      Begin VB.Frame fraDokter 
         Caption         =   "Data Dokter"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   240
         TabIndex        =   46
         Top             =   2520
         Width           =   12135
         Begin MSDataGridLib.DataGrid dgDokter 
            Height          =   2175
            Left            =   120
            TabIndex        =   25
            Top             =   240
            Width           =   11895
            _ExtentX        =   20981
            _ExtentY        =   3836
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
            HeadLines       =   2
            RowHeight       =   16
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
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
      End
      Begin VB.Frame Frame2 
         Caption         =   "Data Pelayanan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   240
         TabIndex        =   42
         Top             =   1200
         Width           =   12135
         Begin VB.TextBox txtPoli 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   330
            Left            =   240
            TabIndex        =   21
            Top             =   600
            Width           =   2415
         End
         Begin VB.TextBox txtDokter 
            Appearance      =   0  'Flat
            Height          =   330
            Left            =   8520
            TabIndex        =   24
            Top             =   600
            Width           =   3375
         End
         Begin VB.TextBox txtTglPeriksa 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   330
            Left            =   2760
            TabIndex        =   22
            Top             =   600
            Width           =   2175
         End
         Begin VB.TextBox txtPrevDokter 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   330
            Left            =   5040
            TabIndex        =   23
            Top             =   600
            Width           =   3375
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Ruang Pemeriksaan"
            Height          =   210
            Left            =   240
            TabIndex        =   47
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Dokter Pemeriksa Sekarang"
            Height          =   210
            Left            =   8520
            TabIndex        =   45
            Top             =   360
            Width           =   2235
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Tanggal Pemeriksaan"
            Height          =   210
            Left            =   2760
            TabIndex        =   44
            Top             =   360
            Width           =   1710
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Dokter Pemeriksa Sebelumnya"
            Height          =   210
            Left            =   5040
            TabIndex        =   43
            Top             =   360
            Width           =   2475
         End
      End
      Begin VB.CommandButton cmdBatalDokter 
         Caption         =   "Tutu&p"
         Height          =   375
         Left            =   10440
         TabIndex        =   27
         Top             =   5160
         Width           =   1935
      End
      Begin VB.CommandButton cmdSimpanDokter 
         Caption         =   "&Simpan"
         Height          =   375
         Left            =   8400
         TabIndex        =   26
         Top             =   5160
         Width           =   1935
      End
      Begin VB.Frame Frame5 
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
         Left            =   240
         TabIndex        =   33
         Top             =   360
         Width           =   12135
         Begin VB.TextBox txtNamaPasien 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   3960
            MaxLength       =   50
            TabIndex        =   16
            Top             =   480
            Width           =   3015
         End
         Begin VB.TextBox txtNoCM 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   1800
            MaxLength       =   12
            TabIndex        =   15
            Top             =   480
            Width           =   2055
         End
         Begin VB.TextBox txtNoPendaftaran 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   240
            MaxLength       =   10
            TabIndex        =   14
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtJK 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   7080
            MaxLength       =   9
            TabIndex        =   17
            Top             =   480
            Width           =   1455
         End
         Begin VB.Frame Frame6 
            Caption         =   "Umur"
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
            Left            =   8640
            TabIndex        =   34
            Top             =   240
            Width           =   2775
            Begin VB.TextBox txtThn 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   315
               Left            =   240
               MaxLength       =   6
               TabIndex        =   18
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox txtBln 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   315
               Left            =   1080
               MaxLength       =   6
               TabIndex        =   19
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox txtHr 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   20
               Top             =   240
               Width           =   375
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "thn"
               Height          =   210
               Left            =   720
               TabIndex        =   37
               Top             =   285
               Width           =   285
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "bln"
               Height          =   210
               Left            =   1560
               TabIndex        =   36
               Top             =   285
               Width           =   240
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "hr"
               Height          =   210
               Left            =   2400
               TabIndex        =   35
               Top             =   285
               Width           =   165
            End
         End
         Begin VB.Label lblNamaPasien 
            AutoSize        =   -1  'True
            Caption         =   "Nama Pasien"
            Height          =   210
            Left            =   3960
            TabIndex        =   41
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "No. CM"
            Height          =   210
            Left            =   1800
            TabIndex        =   40
            Top             =   240
            Width           =   585
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "No. Pendaftaran"
            Height          =   210
            Left            =   240
            TabIndex        =   39
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label lblJnsKlm 
            AutoSize        =   -1  'True
            Caption         =   "Jenis Kelamin"
            Height          =   210
            Left            =   7080
            TabIndex        =   38
            Top             =   240
            Width           =   1065
         End
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   10000
      Left            =   14880
      Top             =   600
   End
   Begin VB.Frame fraInfoPembayaranTerakhir 
      Caption         =   "Informasi Status Pembayaran Terakhir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Left            =   3000
      TabIndex        =   59
      Top             =   2520
      Visible         =   0   'False
      Width           =   12375
      Begin VB.Frame Frame7 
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
         Left            =   360
         TabIndex        =   63
         Top             =   360
         Width           =   11655
         Begin VB.TextBox txtNmPasien 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   4080
            MaxLength       =   50
            TabIndex        =   74
            Top             =   480
            Width           =   3015
         End
         Begin VB.TextBox txtCM 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   1800
            MaxLength       =   12
            TabIndex        =   73
            Top             =   480
            Width           =   2175
         End
         Begin VB.TextBox txtNomorPendaftaran 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   240
            MaxLength       =   10
            TabIndex        =   72
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtJenisKelamin 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   7200
            MaxLength       =   9
            TabIndex        =   71
            Top             =   480
            Width           =   1455
         End
         Begin VB.Frame Frame8 
            Caption         =   "Umur"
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
            Left            =   8760
            TabIndex        =   64
            Top             =   240
            Width           =   2775
            Begin VB.TextBox txttahun 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   315
               Left            =   240
               MaxLength       =   6
               TabIndex        =   67
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox txtBulan 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   315
               Left            =   1080
               MaxLength       =   6
               TabIndex        =   66
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox txtHari 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   65
               Top             =   240
               Width           =   375
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               Caption         =   "thn"
               Height          =   210
               Left            =   720
               TabIndex        =   70
               Top             =   285
               Width           =   285
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "bln"
               Height          =   210
               Left            =   1560
               TabIndex        =   69
               Top             =   285
               Width           =   240
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "hr"
               Height          =   210
               Left            =   2400
               TabIndex        =   68
               Top             =   285
               Width           =   165
            End
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Nama Pasien"
            Height          =   210
            Left            =   4080
            TabIndex        =   78
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "No. CM"
            Height          =   210
            Left            =   1800
            TabIndex        =   77
            Top             =   240
            Width           =   585
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "No. Pendaftaran"
            Height          =   210
            Left            =   240
            TabIndex        =   76
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Jenis Kelamin"
            Height          =   210
            Left            =   7200
            TabIndex        =   75
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Detail Informasi Pembayaran"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   360
         TabIndex        =   61
         Top             =   1560
         Width           =   11655
         Begin MSDataGridLib.DataGrid dgInfoPembayaran 
            Height          =   1335
            Left            =   360
            TabIndex        =   62
            Top             =   360
            Width           =   10935
            _ExtentX        =   19288
            _ExtentY        =   2355
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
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
               BeginProperty Column00 
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
      End
      Begin VB.CommandButton cmdTutupInfoPembayaran 
         Caption         =   "Tutup"
         Height          =   495
         Left            =   10320
         TabIndex        =   60
         Top             =   3600
         Width           =   1335
      End
   End
   Begin VB.Frame fraCari 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   0
      TabIndex        =   28
      Top             =   6960
      Width           =   19095
      Begin VB.CommandButton cmdEResep 
         Appearance      =   0  'Flat
         Caption         =   "&E-Resep"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   7200
         TabIndex        =   97
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdWaitingList 
         Appearance      =   0  'Flat
         Caption         =   "Pasien MRS"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   8880
         TabIndex        =   96
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdPanggil 
         Appearance      =   0  'Flat
         Caption         =   "&Panggil"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   13920
         TabIndex        =   89
         Top             =   240
         Width           =   1695
      End
      Begin VB.Frame Frame3 
         Height          =   615
         Left            =   3000
         TabIndex        =   55
         Top             =   120
         Visible         =   0   'False
         Width           =   2655
         Begin VB.CommandButton cmdOdonto 
            Appearance      =   0  'Flat
            Caption         =   "&Odontogram"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Left            =   1440
            TabIndex        =   56
            Top             =   120
            Width           =   1095
         End
         Begin VB.CommandButton cmdAnamnesa 
            Appearance      =   0  'Flat
            Caption         =   "&Anamnesa Mata"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Left            =   120
            TabIndex        =   50
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tut&up"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   17280
         TabIndex        =   13
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdTP 
         Caption         =   "&Transaksi Pelayanan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   15600
         TabIndex        =   12
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox txtParameter 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   440
         Width           =   2775
      End
      Begin VB.CommandButton cmdNapza 
         Appearance      =   0  'Flat
         Caption         =   "Rehabilitasi Nap&za"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   8880
         TabIndex        =   54
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdBatalPeriksa 
         Appearance      =   0  'Flat
         Caption         =   "&Batal Periksa"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   12240
         TabIndex        =   10
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdPasienPulangRJ 
         Appearance      =   0  'Flat
         Caption         =   "&Pasien Pulang"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   10560
         TabIndex        =   58
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdPesanDarah 
         Appearance      =   0  'Flat
         Caption         =   "Pesan Da&rah"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   7200
         TabIndex        =   53
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdOrder 
         Appearance      =   0  'Flat
         Caption         =   "&Pesan Pelayanan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   7200
         TabIndex        =   11
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Masukkan Nama Pasien /  No.CM"
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   29
         Top             =   195
         Width           =   2640
      End
   End
   Begin VB.Frame fraDaftar 
      Caption         =   "Daftar Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5415
      Left            =   0
      TabIndex        =   30
      Top             =   1560
      Width           =   19095
      Begin VB.CheckBox chkPasienSudahBayar 
         Caption         =   "Pasien Sudah Bayar"
         Height          =   255
         Left            =   120
         TabIndex        =   79
         Top             =   5040
         Width           =   3015
      End
      Begin VB.Frame Frame1 
         Caption         =   "Periode"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   9360
         TabIndex        =   48
         Top             =   120
         Width           =   5775
         Begin VB.CommandButton cmdCari 
            Caption         =   "&Cari"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   615
         End
         Begin MSComCtl2.DTPicker dtpAwal 
            Height          =   375
            Left            =   840
            TabIndex        =   0
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy HH:mm"
            Format          =   174063619
            UpDown          =   -1  'True
            CurrentDate     =   38212
         End
         Begin MSComCtl2.DTPicker dtpAkhir 
            Height          =   375
            Left            =   3480
            TabIndex        =   1
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy HH:mm"
            Format          =   174063619
            UpDown          =   -1  'True
            CurrentDate     =   38212
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "s/d"
            Height          =   210
            Left            =   3120
            TabIndex        =   49
            Top             =   315
            Width           =   255
         End
      End
      Begin MSDataGridLib.DataGrid dgDaftarPasienRJ 
         Height          =   3975
         Left            =   120
         TabIndex        =   8
         Top             =   960
         Width           =   18855
         _ExtentX        =   33258
         _ExtentY        =   7011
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
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcStatusPeriksa 
         Height          =   330
         Left            =   5160
         TabIndex        =   7
         Top             =   480
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   "DataCombo1"
      End
      Begin MSDataListLib.DataCombo dcJenisPasien 
         Height          =   330
         Left            =   6840
         TabIndex        =   5
         Top             =   480
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcKelas 
         Height          =   330
         Left            =   7320
         TabIndex        =   6
         Top             =   480
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid dgDaftarPasienRJrujukan 
         Height          =   3495
         Left            =   120
         TabIndex        =   86
         Top             =   1080
         Visible         =   0   'False
         Width           =   15015
         _ExtentX        =   26485
         _ExtentY        =   6165
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BackColor       =   16776960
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
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin MSDataListLib.DataCombo DcRuangPerujuk 
         Height          =   330
         Left            =   2880
         TabIndex        =   87
         Top             =   480
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.Label lblruangperujuk 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ruang Perujuk"
         Height          =   210
         Left            =   2880
         TabIndex        =   88
         Top             =   240
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.Label lblJumData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data 0/0"
         ForeColor       =   &H00FF0000&
         Height          =   210
         Left            =   120
         TabIndex        =   52
         Top             =   600
         Width           =   720
      End
      Begin VB.Label lblStatusPeriksa 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status Periksa"
         Height          =   210
         Left            =   5160
         TabIndex        =   51
         Top             =   240
         Width           =   1140
      End
   End
   Begin VB.Frame fraPilih 
      Height          =   615
      Left            =   0
      TabIndex        =   31
      Top             =   960
      Width           =   19095
      Begin VB.OptionButton optPasienPoliklinik 
         Caption         =   "Pasien Poliklinik"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2040
         TabIndex        =   3
         Top             =   180
         Width           =   6975
      End
      Begin VB.OptionButton optRujukan 
         Caption         =   "Pasien Rujukan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   9240
         TabIndex        =   4
         Top             =   180
         Visible         =   0   'False
         Width           =   2295
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   405
      Left            =   0
      TabIndex        =   57
      Top             =   7740
      Width           =   19095
      _ExtentX        =   33681
      _ExtentY        =   714
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   13
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   1790
            MinWidth        =   1764
            Text            =   "Rincian Biaya (F1)"
            TextSave        =   "Rincian Biaya (F1)"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   4436
            MinWidth        =   4410
            Text            =   "Detail Rincian Biaya Sementara (F10)"
            TextSave        =   "Detail Rincian Biaya Sementara (F10)"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2850
            MinWidth        =   2824
            Text            =   "Ubah Dokter (Ctrl+F2)"
            TextSave        =   "Ubah Dokter (Ctrl+F2)"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   3378
            MinWidth        =   3352
            Text            =   "Ubah Data Pasien (Ctrl+F3)"
            TextSave        =   "Ubah Data Pasien (Ctrl+F3)"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Visible         =   0   'False
            Object.Width           =   1897
            MinWidth        =   706
            Text            =   "Refresh Data (F5)"
            TextSave        =   "Refresh Data (F5)"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   3026
            MinWidth        =   3000
            Text            =   "Cetak Daftar Pasien (F9)"
            TextSave        =   "Cetak Daftar Pasien (F9)"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   4304
            MinWidth        =   4304
            Text            =   "Selesai Periksa ( F11)"
            TextSave        =   "Selesai Periksa ( F11)"
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   3202
            MinWidth        =   3176
            Text            =   "Surat Keterangan(Ctrl+Z)"
            TextSave        =   "Surat Keterangan(Ctrl+Z)"
         EndProperty
         BeginProperty Panel9 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Visible         =   0   'False
            Object.Width           =   0
            MinWidth        =   3951
            Text            =   "Keterangan Keluhan(Ctrl+Q)"
            TextSave        =   "Keterangan Keluhan(Ctrl+Q)"
         EndProperty
         BeginProperty Panel10 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2566
            Text            =   "Suket Rapid Test (F4)"
            TextSave        =   "Suket Rapid Test (F4)"
         EndProperty
         BeginProperty Panel11 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2566
            Text            =   "Suket Swab Test (F7)"
            TextSave        =   "Suket Swab Test (F7)"
         EndProperty
         BeginProperty Panel12 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2566
            Text            =   "Suket TCM (Ctrl+F7)"
            TextSave        =   "Suket TCM (Ctrl+F7)"
         EndProperty
         BeginProperty Panel13 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2566
            Text            =   "Suket Swab 2 (F3)"
            TextSave        =   "Suket Swab 2 (F3)"
         EndProperty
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
   End
   Begin VB.Label lblJumDataRujukan 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data 0/0"
      ForeColor       =   &H00FF0000&
      Height          =   210
      Left            =   7320
      TabIndex        =   85
      Top             =   720
      Visible         =   0   'False
      Width           =   720
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmDaftarPasienRJ.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin WMPLibCtl.WindowsMediaPlayer WindowsMediaPlayer1 
      Height          =   375
      Left            =   0
      TabIndex        =   84
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
      URL             =   ""
      rate            =   1
      balance         =   0
      currentPosition =   0
      defaultFrame    =   ""
      playCount       =   1
      autoStart       =   -1  'True
      currentMarker   =   0
      invokeURLs      =   -1  'True
      baseURL         =   ""
      volume          =   50
      mute            =   0   'False
      uiMode          =   "full"
      stretchToFit    =   0   'False
      windowlessVideo =   0   'False
      enabled         =   -1  'True
      enableContextMenu=   -1  'True
      fullScreen      =   0   'False
      SAMIStyle       =   ""
      SAMILang        =   ""
      SAMIFilename    =   ""
      captioningID    =   ""
      enableErrorDialogs=   0   'False
      _cx             =   2355
      _cy             =   661
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Sesudah :"
      Height          =   255
      Left            =   5160
      TabIndex        =   83
      Top             =   720
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "Sebelum :"
      Height          =   255
      Left            =   2880
      TabIndex        =   82
      Top             =   720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label lblJumData01 
      BackStyle       =   0  'Transparent
      Caption         =   "Label20"
      Height          =   255
      Left            =   6120
      TabIndex        =   81
      Top             =   720
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lblJumData0 
      BackStyle       =   0  'Transparent
      Caption         =   "Label19"
      Height          =   255
      Left            =   3840
      TabIndex        =   80
      Top             =   720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   17160
      Picture         =   "frmDaftarPasienRJ.frx":368B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmDaftarPasienRJ.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   17175
   End
End
Attribute VB_Name = "frmDaftarPasienRJ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim strFilterDokter As String
Dim dTglMasuk As Date
Dim i As Integer
Dim strFilterKelas As String

Private Sub chkPasienSudahBayar_Click()
Call cmdCari_Click
End Sub

Private Sub cmdAnamnesa_Click()
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    Me.Enabled = False
        If optPasienPoliklinik.value = True Then
            strSQLx = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Pemeriksa") & "'"
        Else
            strSQLx = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Perujuk") & "'"
        End If
        msubRecFO rsx, strSQLx
        If rsx.EOF = False Then
        mstrKdDokter = rsx(0).value
        End If
        If optPasienPoliklinik.value = True Then
            mstrNamaDokter = dgDaftarPasienRJ.Columns("Dokter Pemeriksa")
        Else
             mstrNamaDokter = ""
'            mstrNamaDokter = dgDaftarPasienRJ.Columns("Dokter Perujuk")
        End If
    With frmCatatanAnamasePasien
        .Show
        
        .txtPemeriksa.Text = mstrNamaDokter
    
        .fraDokter.Visible = False
    End With

End Sub

Private Sub cmdBatalDokter_Click()
    fraDokterP.Visible = False
    fraDokterP.Enabled = False
    fraPilih.Enabled = True
    fraDaftar.Enabled = True
    fraCari.Enabled = True
End Sub

Public Sub PostingHutangPenjaminPasien_AU(strStatus As String)
    On Error GoTo hell_
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, dgDaftarPasienRJ.Columns("No. Registrasi").value)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, strStatus)

        .ActiveConnection = dbConn
        .CommandText = "dbo.PostingHutangPenjaminPasien_AU"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value").value <> 0 Then
            MsgBox "Ada kesalahan dalam proses update HP pasien", vbCritical, "Validasi"
        End If
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing

    Exit Sub
hell_:
    msubPesanError
End Sub

Private Sub cmdBatalPeriksa_Click()
    On Error GoTo errLoad
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    If MsgBox("Apakah Anda Yakin akan membatalkan Perawatan Pasien " & dgDaftarPasienRJ.Columns("Nama Pasien").value & "", vbQuestion + vbYesNo, "Konfirmasi") = vbNo Then Exit Sub
    strSQL = "Select count(*) from DetailBiayaPelayanan where noPendaftaran='" & dgDaftarPasienRJ.Columns("No. Registrasi") & "' and KdRuangan <> '" & mstrKdRuangan & "'"
    Call msubRecFO(rs, strSQL)
    If (rs(0) <> 0) Then
        MsgBox "Pelayanan yang didapat di ruangan lain harus dihapus terlebih dahulu", vbExclamation, "Validasi"
        Exit Sub
    End If
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, dgDaftarPasienRJ.Columns("No. Registrasi").value)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, dgDaftarPasienRJ.Columns("NoCM").value)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dgDaftarPasienRJ.Columns("TglMasuk").value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("OutputMsg", adChar, adParamOutput, 1, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.cek_PelayananPasienBatalDiperiksa"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value").value <> 0 Then
            MsgBox "Ada kesalahan dalam pembatalan pasien", vbCritical, "Validasi"
        Else
            If LCase(.Parameters("OutputMsg").value) = "t" Then
                MsgBox "Pelayanan yang didapat harus dihapus terlebih dahulu", vbExclamation, "Validasi"
            Else
                Call Pembatalan
            End If
            Call Add_HistoryLoginActivity("Add_PasienRJBatalDiPeriksa")
        End If
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing

'    Call cmdCari_Click

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Public Sub Pembatalan()
    On Error GoTo errLoad

    If optRujukan.value = True Then Exit Sub
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub

    frmDaftarPasienRJ.Enabled = False
    With frmBatalDirawatSementaraF2
        .Show
        .txtNoCM.Text = dgDaftarPasienRJ.Columns("NoCM").value
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns("Nama Pasien").value
        If dgDaftarPasienRJ.Columns("JK").value = "P" Then
            .txtJK.Text = "Perempuan"
        Else
            .txtJK.Text = "Laki-Laki"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        .txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns(0).value 'nopendaftaran
        .txtDokterLama.Text = ""
        .txtRuanganLama.Text = dgDaftarPasienRJ.Columns("Ruangan").value
        .txtKdRuangan.Text = dgDaftarPasienRJ.Columns("KdRuangan").value
        .txtKdSubInstalasi.Text = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
        .dtpTglMasuk.value = dgDaftarPasienRJ.Columns("TglMasuk").value
    End With

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub cmdBatalR_Click()
fmStatusRincian.Visible = False
fraPilih.Enabled = True
fraDaftar.Enabled = True
fraCari.Enabled = True
optSemuaR.value = True
End Sub

Public Sub cmdCari_Click()
    On Error GoTo errLoad
    Dim asql As String

    lblJumData.Caption = "Data 0/0"
    mstrFilter = ""
    strFilterKelas = ""
    If dcKelas.Text = "" Then strFilterKelas = "AND Kelas LIKE '%" & dcKelas.Text & "%'" Else strFilterKelas = "AND Kelas = '" & dcKelas.Text & "' "
    
    If optPasienPoliklinik.value = True Then
        Set rs = Nothing
        If chkPasienSudahBayar.value = vbChecked Then
            asql = "select TOP 200 *,dbo.StatusEresep(Nopendaftaran,'" & mstrKdRuangan & "') as StatusEresep from V_DaftarPasienLamaRJnew_SudahBayar where ([Nama Pasien] like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and Ruangan='" & strNNamaRuangan & "' and TglMasuk between '" & Format(dtpAwal.value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.value, "yyyy/MM/dd HH:mm:59") & "' AND JenisPasien LIKE '%" & dcJenisPasien.Text & "%'" & strFilterKelas & mstrFilter & " and NoPendaftaran not in (select NoPendaftaran from PasienBatalDirawat where PasienBatalDirawat.NoPendaftaran = V_DaftarPasienLamaRJnew_SudahBayar.NoPendaftaran) order by Tglmasuk,[No. Urut] asc"
        Else
            asql = "select TOP 200 *,dbo.StatusEresep(Nopendaftaran,'" & mstrKdRuangan & "') as StatusEresep from V_DaftarPasienLamaRJnew_BelumBayar where ([Nama Pasien] like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and Ruangan='" & strNNamaRuangan & "' and TglMasuk between '" & Format(dtpAwal.value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.value, "yyyy/MM/dd HH:mm:59") & "' AND JenisPasien LIKE '%" & dcJenisPasien.Text & "%'" & strFilterKelas & mstrFilter & " and NoPendaftaran not in (select NoPendaftaran from PasienBatalDirawat where PasienBatalDirawat.NoPendaftaran = V_DaftarPasienLamaRJnew_BelumBayar.NoPendaftaran) order by Tglmasuk,[No. Urut] asc"
        End If
        rs.Open asql, dbConn, adOpenStatic, adLockOptimistic
        Set dgDaftarPasienRJ.DataSource = rs
        Call SetGridPasienRJ
    Else
        Set rs = Nothing
        strSQL = "select top 50 *,dbo.StatusEresep(Nopendaftaran,'" & mstrKdRuangan & "') as StatusEresep from V_DaftarPasienKonsul2 where [ruangan perujuk] like '%" & DcRuangPerujuk.Text & "%' and ( [Nama Pasien] like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and KdRuanganTujuan='" & strNKdRuangan & "' and TglDirujuk between '" & Format(dtpAwal.value, "yyyy-MM-dd HH:mm:00") & "' and '" & Format(dtpAkhir.value, "yyyy-MM-dd HH:mm:59") & "' AND StatusPeriksa LIKE  '%" & IIf(dcStatusPeriksa.Text = "Semua", "", dcStatusPeriksa.Text) & "%' AND JenisPasien LIKE '%" & dcJenisPasien.Text & "%'" & strFilterKelas & mstrFilter & " "
        rs.Open strSQL, dbConn, adOpenStatic, adLockOptimistic
        Set dgDaftarPasienRJ.DataSource = rs
        Call SetGridPasienKonsul
    End If
    lblJumData.Caption = "Data 0/" & rs.RecordCount
    Exit Sub
errLoad:
    Call msubPesanError
    Set rs = Nothing
End Sub

Private Sub cmdDelete_Click()
On Error GoTo errLoad
    If dgOrderResep.ApproxCount = 0 Then Exit Sub
    If dgOrderResep.Columns("Proses Depo").value = "Y" Then MsgBox "Orderan yang telah diproses oleh Depo.", vbExclamation, "Validasi"
    strSQL = "SELECT IdUser FROM StrukOrder WHERE NoOrder ='" & dgOrderResep.Columns("No. Order").value & "'"
    Set rs = Nothing
    Call msubRecFO(rs, strSQL)
    If Not (dgOrderResep.Columns("IdDokterOrder").value = strIDPegawai Or rs(0).value = strIDPegawai) Then MsgBox "Data hanya bisa di hapus oleh dokter yang bersangkutan", vbExclamation, "Validasi": Exit Sub
    If MsgBox("Apakah Yakin Ingin Menghapus Data Eresep Tersebut ?", vbQuestion + vbYesNo, "Medifirst2000 - Konfirmasi") = vbYes Then
        If sp_DeletedEresepPasien() = False Then Exit Sub
    End If
    Call DaftarOrderEresep
    Exit Sub
errLoad:
    msubPesanError
    Set rs = Nothing
End Sub

Private Sub cmdEResep_Click()
On Error GoTo errLoad
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    fraEresep.Visible = True
    
    With fraEresep
        .Left = (Me.Width - .Width) / 2
        '.Top = fraEresep.Top
        .Top = (Me.Height - .Height) / 2
        .Visible = True
        .Enabled = True
    End With

    Call DaftarOrderEresep
    Exit Sub
errLoad:
    msubPesanError
    Set rs = Nothing
    
'    strSQL = "select * from VerifikasiTagihan where nopendaftaran = '" & dgDaftarPasienRJ.Columns(0).Value & "'"
'    Call msubRecFO(rsa, strSQL)
'    If rsa.EOF = False Then
'        MsgBox "Pasien Bersangkutan Sudah Di Verifikasi Di Kasir. Silahkan Batalkan Verifikasi Di Kasir Untuk Input Pelayanan", vbExclamation, "Validasi"
'        Exit Sub
'    End If
'
'    With frmOrderEresepOA
'        .Show
'        .txtNoPendaftaranOA.Text = dgDaftarPasienRJ.Columns(0).Value
'        .txtNoCMOA.Text = dgDaftarPasienRJ.Columns(1).Value
'        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).Value
'
'        .txtRP.Text = mstrNamaRuangan
'        .dtpTglMasuk.Value = dgDaftarPasienRJ.Columns(9).Value
'        If optRujukan.Value = True Then
'            .txtDokter.Text = dgDaftarPasienRJ.Columns(28).Value
'            .txtPenjamin.Text = dgDaftarPasienRJ.Columns(10).Value
'        Else
'            .txtDokter.Text = dgDaftarPasienRJ.Columns(10).Value
'            .txtPenjamin.Text = dgDaftarPasienRJ.Columns(7).Value
'        End If
'        If dgDaftarPasienRJ.Columns(3).Value = "L" Then
'            .txtSex.Text = "Laki-Laki"
'        Else
'            .txtSex.Text = "Perempuan"
'        End If
'        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").Value
'        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").Value
'        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").Value
'        .dcJenisObat.SetFocus
'    End With
    
End Sub



Private Sub cmdLanjutkanR_Click()
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    mstrNoPen = dgDaftarPasienRJ.Columns("No. Registrasi").value
    If dgDaftarPasienRJ.Columns("JenisPasien") <> "UMUM" Then Call PostingHutangPenjaminPasien_AU("A")
    If optSemuaR.value = True Then
        STRStatusRincian = "ALL"
    ElseIf optBelumR.value = True Then
        STRStatusRincian = "BLM"
    ElseIf optSudahR.value = True Then
        STRStatusRincian = "SDH"
    Else
        STRStatusRincian = "ALL"
    End If
    frm_cetak_RincianBiaya.Show
    Call cmdBatalR_Click
End Sub

Private Sub cmdNapza_Click()
    On Error GoTo hell

    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub

    mstrNoPen = dgDaftarPasienRJ.Columns(0).value
    mstrNoCM = dgDaftarPasienRJ.Columns(1).value
    mstrNoLabRad = ""
'    strSQL = "Select NoHasilPeriksa from HasilTindakanMedis Where NoPendaftaran='" & mstrNoPen & "' And NoCM='" & mstrNoCM & "' And KdRuangan='" & mstrKdRuangan & "'"

    strSQL = "Select NoHasilPeriksa from V_RehabilitasiNapza Where NoPendaftaran='" & mstrNoPen & "' And NoCM='" & mstrNoCM & "'"
    Set rsB = Nothing
    Call msubRecFO(rsB, strSQL)
    If rsB.EOF Then
        MsgBox "Tindakan Medis Rehabilitasi Napza pasien masih kosong," & vbNewLine & "harap diisi Jenis Tindakan Medis Rehabilitasi Napza ", vbExclamation, "Validasi"
        Exit Sub
    End If

    mstrNoValidasi = rsB("NoHasilPeriksa")

    With frmRehabilitasiNapza
        .Show
        .txtNoHasilPeriksa.Text = mstrNoValidasi
        .txtNoPendaftaran.Text = mstrNoPen 'dgDaftarPasienRJ.Columns(0).Value
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).value
        If dgDaftarPasienRJ.Columns(3).value = "L" Then
            .txtSex.Text = "Laki-Laki"
        Else
            .txtSex.Text = "Perempuan"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHari.Text = dgDaftarPasienRJ.Columns("UmurHari").value
'        .Show
    End With

    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdOdonto_Click()
    On Error GoTo tangani
    Call subLoadDiagramOdonto
    Exit Sub
tangani:
    Call msubPesanError
End Sub

Private Sub subLoadDiagramOdonto()
    On Error GoTo hell
    Dim blnSudahAda As Boolean
    Dim strTglPeriksa As String

    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub

    strSQL = "select NoPendaftaran,TglPeriksa from DetailCatatanOdonto where NoPendaftaran='" & Me.dgDaftarPasienRJ.Columns(0).value & "'"

    Call msubRecFO(rs, strSQL)
    If rs.EOF Then
        blnSudahAda = False
    Else
        blnSudahAda = True
        strTglPeriksa = rs.Fields.Item("TglPeriksa").value
    End If

    If rs.EOF = False Then strTglPeriksa = rs.Fields.Item("TglPeriksa").value

    mstrNoPen = dgDaftarPasienRJ.Columns(0).value
    mstrNoCM = dgDaftarPasienRJ.Columns(1).value
    If optPasienPoliklinik.value = True Then
        strSQL = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Pemeriksa") & "'"
    Else
        strSQL = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Perujuk") & "'"
    End If
    msubRecFO rs, strSQL
    mstrKdDokter = rs(0).value
    With frmDiagramOdonto
        .Show
        If blnSudahAda Then
            .cmdSimpan.Enabled = True 'False
            .dtpTglPeriksa.value = strTglPeriksa
            .dtpTglPeriksa.Enabled = False
            .cmdCetakOdonto.Enabled = True
        Else
            .cmdSimpan.Enabled = True
            .dtpTglPeriksa.Enabled = True
            .cmdCetakOdonto.Enabled = False
        End If
        .txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns(0).value
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).value
        If dgDaftarPasienRJ.Columns(3).value = "L" Then
            .txtSex.Text = "Laki-Laki"
        Else
            .txtSex.Text = "Perempuan"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        .txtKls.Text = dgDaftarPasienRJ.Columns("Kelas").value
        If optPasienPoliklinik.value = True Then
            .txtJenisPasien.Text = dgDaftarPasienRJ.Columns("JenisPasien").value
        Else
            .txtJenisPasien.Text = dgDaftarPasienRJ.Columns(10).value
        End If
        If optRujukan.value = True Then
            .txtTglDaftar.Text = dgDaftarPasienRJ.Columns(16).value
            mdTglMasuk = dgDaftarPasienRJ.Columns(16).value
            mstrKdKelas = dgDaftarPasienRJ.Columns(17).value
            mstrKelas = dgDaftarPasienRJ.Columns(18).value
            mstrKdSubInstalasi = dgDaftarPasienRJ.Columns(21).value
        Else
            .txtTglDaftar.Text = dgDaftarPasienRJ.Columns(9).value
            mdTglMasuk = dgDaftarPasienRJ.Columns(9).value
            mstrKdKelas = dgDaftarPasienRJ.Columns(16).value
            mstrKelas = dgDaftarPasienRJ.Columns(8).value
            mstrKdSubInstalasi = dgDaftarPasienRJ.Columns(17).value
        End If

        strSQL = "SELECT KdKelompokPasien, IdPenjamin FROM V_KelasTanggunganPenjamin WHERE (NoPendaftaran = '" & mstrNoPen & "')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
            mstrKdJenisPasien = rs("KdKelompokPasien").value
            mstrKdPenjaminPasien = IIf(IsNull(rs("IdPenjamin")), "2222222222", rs("IdPenjamin"))
        End If
        .subLoadDetailCatatanOdonto
    End With
    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdOrder_Click()
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    With frmOrderPelayananNew
         mstrKdKelas = dgDaftarPasienRJ.Columns("KdKelas").value
        .txtNoCM.Text = dgDaftarPasienRJ.Columns("NoCM").value
        .txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns("No. Registrasi")
        .txtNoCMTM.Text = dgDaftarPasienRJ.Columns("NoCM").value
        .txtNoPendaftaranTM.Text = dgDaftarPasienRJ.Columns("No. Registrasi")
        
        .Show
    End With
End Sub

Private Sub cmdPanggil_Click()

strSQL = "select * from antrianpasienregistrasi where statusenabled=3 and tglantrian between '" & Format(Now, "yyyy/MM/dd 00:00:00") & "' and '" & Format(Now, "yyyy/MM/dd 23:59:59") & "' and  nopendaftaran='" & dgDaftarPasienRJ.Columns(0).value & "' and kdruangan ='" & mstrKdRuangan & "'"
Call msubRecFO(rsa1, strSQL)
If rsa1.EOF = False Then
    If optRujukan.value = True Then
        dbConn.Execute "update antrianpasienregistrasi set noantrianorder='" & dgDaftarPasienRJ.Columns(26).value & "' where tglantrian between '" & Format(Now, "yyyy/MM/dd 00:00:00") & "' and '" & Format(Now, "yyyy/MM/dd 23:59:59") & "'and kdruangan='" & mstrKdRuangan & "' and nopendaftaran= '" & dgDaftarPasienRJ.Columns(0).value & "' "
        dbConn.Execute "update antrianpasienregistrasi set statusenabled=2 where kdruangan='" & mstrKdRuangan & "' and statusenabled=3 "
        If MsgBox("Apakah Yakin Panggil Ulang ?", vbQuestion + vbYesNo, "Medifirst2000 - Konfirmasi") = vbNo Then GoTo iq:
    Else
        dbConn.Execute "update antrianpasienregistrasi set statusenabled=2 where kdruangan='" & mstrKdRuangan & "' and statusenabled=3 "
        If MsgBox("Apakah Yakin Panggil Ulang ?", vbQuestion + vbYesNo, "Medifirst2000 - Konfirmasi") = vbNo Then GoTo iq:
    End If
End If
If optRujukan.value = True Then
        dbConn.Execute "update antrianpasienregistrasi set noantrianorder='" & dgDaftarPasienRJ.Columns(26).value & "' where tglantrian between '" & Format(Now, "yyyy/MM/dd 00:00:00") & "' and '" & Format(Now, "yyyy/MM/dd 23:59:59") & "'and kdruangan='" & mstrKdRuangan & "' and nopendaftaran= '" & dgDaftarPasienRJ.Columns(0).value & "' "
End If

    dbConn.Execute "update antrianpasienregistrasi set statusenabled=2 where kdruangan='" & mstrKdRuangan & "' and statusenabled=3 "
    dbConn.Execute "update antrianpasienregistrasi set statusenabled=1 where nopendaftaran= '" & dgDaftarPasienRJ.Columns(0).value & "' and kdruangan = '" & mstrKdRuangan & "'"
    dbConn.Execute "update antrianpasienregistrasi set statusenabled=3 where nopendaftaran= '" & dgDaftarPasienRJ.Columns(0).value & "' and kdruangan = '" & mstrKdRuangan & "'"
iq:
    cmdCari_Click
    
End Sub

Private Sub cmdPasienPulangRJ_Click()
On Error GoTo hell
'If dgDaftarPasienRJ.Columns(23) <> "" Then
'   MsgBox "Kondisi Pulang Pasien Sudah diisi ", vbCritical, "Info"
'   Exit Sub
'End If

If dgDaftarPasienRJ.Columns(0).value = "" Then Exit Sub
' strSQL11 = "select NoPendaftaran from PasienRJPulang where NoPendaftaran='" & dgDaftarPasienRJ.Columns(0).Value & "'"
' Call msubRecFO(rsC, strSQL11)
' If rsC.RecordCount <> 0 Then
'   MsgBox "Pasien Sudah Pernah Pulang", vbCritical, "Validasi"
'   Exit Sub
' End If
    mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
    frmDaftarPasienRJ.Enabled = False
    
'    Edit By Arikawa 2007-09-04
'    If sp_UpdateJmlPelayananKamarBK(dgDaftarPasienRJ.Columns("No. Registrasi").Value) = False Then Exit Sub

    Call subLoadFormPasienPulangRJ
Exit Sub
hell:
    Call subLoadFormPasienPulangRJ
End Sub

'untuk load data pasien di form Pasien Pulang
Private Sub subLoadFormPasienPulangRJ()
On Error GoTo hell
   mstrNoPen = dgDaftarPasienRJ.Columns(0).value
    mstrNoCM = dgDaftarPasienRJ.Columns(1).value
    strTglLahir = dgDaftarPasienRJ.Columns("TglLahir").value
    mstrNamaDokter = dgDaftarPasienRJ.Columns("Dokter Pemeriksa").value
    With frmPasienPulangRJ
        .Show
        .txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns(0).value
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).value
        .dtpTglKeluar.value = dgDaftarPasienRJ.Columns(9).value
        If dgDaftarPasienRJ.Columns(3).value = "P" Then
             .txtSex.Text = "Perempuan"
        Else
             .txtSex.Text = "Laki-Laki"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns(12).value
        .txtBln.Text = dgDaftarPasienRJ.Columns(13).value
        .txtHari.Text = dgDaftarPasienRJ.Columns(14).value
        .txtNoPemakaian.Text = dgDaftarPasienRJ.Columns(10).value
        .txtTglMasuk.Text = dgDaftarPasienRJ.Columns(9).value
        .txtKeterangan.Text = "" 'dgDaftarPasienRJ.Columns(17).Value
        .txtJenisPasien.Text = dgDaftarPasienRJ.Columns("JenisPasien").value
    End With
Exit Sub
hell:
End Sub

Private Sub cmdPesanDarah_Click()
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    With frmPemesananDarah
        .txtNoCM = dgDaftarPasienRJ.Columns(1).value
        .txtNoPendaftaran = dgDaftarPasienRJ.Columns(0).value
        .txtNamaPasien = dgDaftarPasienRJ.Columns("Nama Pasien").value

        If dgDaftarPasienRJ.Columns("JK").value = "P" Then
            txtJK.Text = "Perempuan"
        Else
            txtJK.Text = "Laki-Laki"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        .txtSubInstalasi.Text = dgDaftarPasienRJ.Columns("Poliklinik").value
        mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
        .Show
    End With
End Sub

Private Sub cmdSimpanDokter_Click()
    If mstrKdDokter = "" Then
        MsgBox "Pilih dulu dokternya", vbCritical, "Validasi"
        txtDokter.SetFocus
        Exit Sub
    End If
    Call cmdBatalDokter_Click
    If optPasienPoliklinik.value = True Then
        If sp_UbahDokter() = False Then Exit Sub
    Else
        If sp_UbahDokterPerujuk() = False Then Exit Sub
        If dcStatusPeriksa.BoundText = "01" Then
            strSQLx = "UPDATE PasienRujukan SET StatusPeriksa='Y' WHERE NoPendaftaran='" & dgDaftarPasienRJ.Columns(0).value & "' AND TglDirujuk='" & Format(dgDaftarPasienRJ.Columns(9).value, "yyyy/MM/dd HH:mm:ss") & "'"
            Call msubRecFO(rsx, strSQLx)
        End If
    End If
    
    Call subLoadFormTP
    Call cmdCari_Click
End Sub
Sub ubahDokter()
 If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
        With fraDokterP
            .Left = (Me.Width - .Width) / 2
            .Top = fraDaftar.Top
            .Visible = True
            .Enabled = True
        End With
        
        fraPilih.Enabled = False
        fraDaftar.Enabled = False
        fraCari.Enabled = False
        txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns(0).value
        txtNoCM.Text = dgDaftarPasienRJ.Columns(1).value
        txtNamaPasien.Text = dgDaftarPasienRJ.Columns("Nama Pasien").value
        If dgDaftarPasienRJ.Columns("JK").value = "P" Then
            txtJK.Text = "Perempuan"
        Else
            txtJK.Text = "Laki-Laki"
        End If
        If optRujukan.value = False Then
            txtPoli.Text = dgDaftarPasienRJ.Columns("Ruangan").value
        Else
            txtPoli.Text = dgDaftarPasienRJ.Columns("Ruangan Tujuan").value
        End If
        txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        If optRujukan.value = False Then
            dTglMasuk = dgDaftarPasienRJ.Columns("TglMasuk").value
        Else
            dTglMasuk = dgDaftarPasienRJ.Columns("TglDirujuk").value
        End If
        txtTglPeriksa.Text = Format(dTglMasuk, "dd MMMM yyyy HH:mm:ss")
        mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
        txtDokter.Text = ""
'        txtDokter.SetFocus
        If optRujukan.value = False Then
            Label6.Caption = "Dokter Pemeriksa Sebelumnya"
            txtPrevDokter.Text = dgDaftarPasienRJ.Columns("Dokter Pemeriksa").value
        Else
            If dgDaftarPasienRJ.Columns("Dokter Pemeriksaan") = "" Then
                Label6.Caption = "Dokter Perujuk"
                txtPrevDokter.Text = dgDaftarPasienRJ.Columns("Dokter Perujuk").value
            Else
                Label6.Caption = "Dokter Pemeriksa Sebelumnya"
                txtPrevDokter.Text = dgDaftarPasienRJ.Columns("Dokter Pemeriksaan").value
            End If
        End If
        mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
End Sub

Private Sub cmdTambah_Click()
    strSQL = "select * from VerifikasiTagihan where nopendaftaran = '" & dgDaftarPasienRJ.Columns(0).value & "'"
    Call msubRecFO(rsa, strSQL)
    If rsa.EOF = False Then
        MsgBox "Pasien Bersangkutan Sudah Di Verifikasi Di Kasir. Silahkan Batalkan Verifikasi Di Kasir Untuk Input Pelayanan", vbExclamation, "Validasi"
        Exit Sub
    End If

    With frmOrderEresepOA
        .Show
        .txtNoPendaftaranOA.Text = dgDaftarPasienRJ.Columns(0).value
        .txtNoCMOA.Text = dgDaftarPasienRJ.Columns(1).value
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).value

        .txtRP.Text = mstrNamaRuangan
        .dtpTglMasuk.value = dgDaftarPasienRJ.Columns(9).value
        If optRujukan.value = True Then
            .txtDokter.Text = dgDaftarPasienRJ.Columns(28).value
            .txtPenjamin.Text = dgDaftarPasienRJ.Columns(10).value
        Else
            .txtDokterDPJP.Text = dgDaftarPasienRJ.Columns(10).value
            .txtDokter.Text = dgDaftarPasienRJ.Columns(10).value
            .txtPenjamin.Text = dgDaftarPasienRJ.Columns(7).value
        End If
        If dgDaftarPasienRJ.Columns(3).value = "L" Then
            .txtSex.Text = "Laki-Laki"
        Else
            .txtSex.Text = "Perempuan"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        Call frmOrderEresepOA.dgDokter_DblClick
        .dcJenisObat.SetFocus
    End With
End Sub

Public Sub cmdTP_Click()

    On Error GoTo hell
    Dim strCekDokter As String
    Dim rsCekDokter As New ADODB.recordset
    
    
    strSQL = "select * from VerifikasiTagihan where nopendaftaran = '" & dgDaftarPasienRJ.Columns(0).value & "'"
    Call msubRecFO(rsa, strSQL)
    If rsa.EOF = False Then
        MsgBox "Pasien Bersangkutan Sudah Di Verifikasi Di Kasir. Silahkan Batalkan Verifikasi Di Kasir Untuk Input Pelayanan", vbExclamation, "Validasi"
        Exit Sub
    End If
    
   
    If dgDaftarPasienRJ.ApproxCount = 0 Or dgDaftarPasienRJ.ApproxCount = 0 Then
        MsgBox "Data Pasien Tidak Ada, Yang Macam Mana Nya???", vbInformation
        Exit Sub
    End If
    If optRujukan.value = False Then ' Di tambah tanggal 8 12 17 untuk memisahkan dokter pasien yg rujukan dan bukan
    
'        strCekDokter = "SELECT KdJenisPegawai FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
'            "WHERE KdJenisPegawai IN (SELECT Value FROM dbo.SettingGlobal WHERE Prefix='KdJenisPegawaiDokter') " & _
'            "AND NoPendaftaran='" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'"
        strCekDokter = "SELECT KdJenisPegawai FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
            "WHERE KdJenisPegawai IN (SELECT KdJenisPegawai FROM dbo.JenisPegawai WHERE JenisPegawai LIKE '%dokter%') " & _
            "AND NoPendaftaran='" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'"
        Call msubRecFO(rsCekDokter, strCekDokter)
    Else
        strCekDokter = "SELECT NoPendaftaran " & _
                       "FROM PasienRujukanPemeriksa INNER JOIN DataPegawai ON PasienRujukanPemeriksa.IdDokterPemeriksa = DataPegawai.IdPegawai INNER JOIN Ruangan ON PasienRujukanPemeriksa.KdRuangan = Ruangan.KdRuangan " & _
                       "WHERE (NoPendaftaran = '" & dgDaftarPasienRJ.Columns("No. Registrasi") & "') AND PasienRujukanPemeriksa.KdRuangan=" & mstrKdRuangan & ""
        
'        strCekDokter = "SELECT KdJenisPegawai FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
'            "WHERE KdJenisPegawai IN(SELECT Value FROM dbo.SettingGlobal WHERE Prefix='KdJenisPegawaiDokter') " & _
'            "AND NoPendaftaran='" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'"
        Call msubRecFO(rsCekDokter, strCekDokter)
    End If
    If rsCekDokter.RecordCount <> 0 Then
        If dcStatusPeriksa.BoundText = "01" Then
            strSQLx = "UPDATE PasienRujukan SET StatusPeriksa='Y' WHERE NoPendaftaran='" & dgDaftarPasienRJ.Columns(0).value & "' AND TglDirujuk='" & Format(dgDaftarPasienRJ.Columns(9).value, "yyyy/MM/dd HH:mm:ss") & "'"
            Call msubRecFO(rsx, strSQLx)
        End If
        Call subLoadFormTP
        Call cmdCari_Click
    Else
        Call ubahDokter
    End If
    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdTutup_Click()
    Set rs = Nothing
    Unload Me
End Sub

Private Sub cmdTutupEresep_Click()
fraEresep.Visible = False
End Sub

Private Sub cmdTutupInfoPembayaran_Click()
    fraInfoPembayaranTerakhir.Visible = False
'    fraInfoPembayaranTerakhir.Enabled = False
    fraPilih.Enabled = True
    fraDaftar.Enabled = True
    fraCari.Enabled = True

    'Call Form_Load
End Sub

Private Sub cmdViewUbah_Click()
If dgOrderResep.ApproxCount = 0 Then Exit Sub
    With frmOrderEresepOA
        .Show
        .txtNoOrder.Text = dgOrderResep.Columns("No. Order").value
        .txtNoPendaftaranOA.Text = dgDaftarPasienRJ.Columns(0).value
        .txtNoCMOA.Text = dgDaftarPasienRJ.Columns(1).value
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).value
                If optRujukan.value = True Then
            .txtDokter.Text = dgDaftarPasienRJ.Columns(28).value
            .txtPenjamin.Text = dgDaftarPasienRJ.Columns(10).value
        Else
            .txtDokter.Text = dgDaftarPasienRJ.Columns(10).value
            .txtPenjamin.Text = dgDaftarPasienRJ.Columns(7).value
        End If
        
        .txtRP.Text = mstrNamaRuangan
        .dtpTglMasuk.value = dgDaftarPasienRJ.Columns(9).value
        If dgDaftarPasienRJ.Columns(3).value = "L" Then
            .txtSex.Text = "Laki-Laki"
        Else
            .txtSex.Text = "Perempuan"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        .DataBarang
        If dgOrderResep.Columns("Proses Depo").value = "T" Then
            strSQL = "SELECT IdUser FROM StrukOrder WHERE NoOrder ='" & dgOrderResep.Columns("No. Order").value & "'"
            Set rs = Nothing
            Call msubRecFO(rs, strSQL)
            If Not (dgOrderResep.Columns(5).value = strIDPegawai Or rs(0).value = strIDPegawai) Then
                .cmdSimpan.Enabled = False
            Else
                .cmdSimpan.Enabled = True
            End If
        End If
        Call frmOrderEresepOA.dgDokter_DblClick
        .dcJenisObat.SetFocus
        blnEresep = True
    End With
End Sub

Public Sub DaftarOrderEresep()
On Error GoTo errLoad
    strSQL = "SELECT DISTINCT NoOrder AS [NO. ORDER], TglOrder AS [TGL ORDER],Ruangan.NamaRuangan AS [NAMA DEPO], NamaDokter AS [NAMA DOKTER], StatusProses AS [Proses Depo], IdDokterOrder " & _
             "FROM V_StrukOrderEResepOAPasien INNER JOIN Ruangan ON V_StrukOrderEResepOAPasien.KdRuanganTujuan = Ruangan.KdRuangan WHERE NoPendaftaran='" & dgDaftarPasienRJ.Columns(0).value & "' "
    Set rs = Nothing
    Call msubRecFO(rs, strSQL)
    Set dgOrderResep.DataSource = rs
    Call SetGridOrderEResep
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub cmdWaitingList_Click()
On Error GoTo ERRKG
    If CheckInstalasiRawatInap("02") = True Then MsgBox "Status pasien MRS tidak bisa diberikan pada pasien rawat inap", vbExclamation: Exit Sub
    strSQLz = "SELECT * FROM dbo.PasienWaitinglist WHERE NoPendaftaran = '" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'"
    Call msubRecFO(rsz, strSQLz)
    If rsz.EOF = False Then
        If rsz("StatusMasukRI").value = "Y" Then MsgBox "Pasien tersebut sudah didaftarkan ke rawat inap", vbExclamation: Exit Sub
        If rsz("StatusMasukRI").value = "B" Then MsgBox "Pasien tersebut telah dibatalkan", vbExclamation: Exit Sub
        If MsgBox("Pasien tersebut sudah diberikan status Waitinglist, apakah ingin menghapusnya?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
'        strSQL = "INSERT INTO dbo.HistoryPasienWaitinglist SELECT NoPendaftaran , KdRuanganAsal , StatusMasukRI , TglPesan , IdPesan , NamaPC , LocalIP , GETDATE() , '" & strIDPegawaiAktif & "' , '" & ws1.LocalHostName & "' , '" & ws1.LocalIP & "' FROM dbo.PasienWaitinglist WHERE NoPendaftaran = '" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'; UPDATE dbo.PasienWaitinglist SET KdRuanganAsal = '" & dgDaftarPasienRJ.Columns("KdRuangan") & "' , TglPesan = GETDATE() , IdPesan = '" & strIDPegawaiAktif & "' , NamaPC = '" & ws1.LocalHostName & "' , LocalIP = '" & ws1.LocalIP & "' WHERE NoPendaftaran = '" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'"
        strSQL = "INSERT INTO dbo.HistoryPasienWaitinglist SELECT NoPendaftaran , KdRuanganAsal , StatusMasukRI , TglPesan , IdPesan , NamaPC , LocalIP , GETDATE() , '" & strIDPegawaiAktif & "' , '" & ws1.LocalHostName & "' , '" & ws1.LocalIP & "' FROM dbo.PasienWaitinglist WHERE NoPendaftaran = '" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'; DELETE FROM dbo.PasienWaitinglist WHERE NoPendaftaran = '" & dgDaftarPasienRJ.Columns("No. Registrasi") & "'"
        Call msubRecFO(rs, strSQL)
        MsgBox "Penghapusan status berhasil", vbInformation
    Else
        strSQL = "INSERT INTO dbo.PasienWaitinglist VALUES ('" & dgDaftarPasienRJ.Columns("No. Registrasi") & "' , '" & dgDaftarPasienRJ.Columns("KdRuangan") & "' , 'T' , GETDATE() , '" & strIDPegawaiAktif & "' , '" & ws1.LocalHostName & "' , '" & ws1.LocalIP & "')"
        Call msubRecFO(rs, strSQL)
        MsgBox "Pemberian status berhasil", vbInformation
    End If
Exit Sub
ERRKG:
    Call msubPesanError
End Sub

Private Sub Command3_Click()

End Sub

Private Sub dcJenisPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcJenisPasien.MatchedWithList = True Then dcKelas.SetFocus
        strSQL = "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' and (JenisPasien LIKE '%" & dcJenisPasien.Text & "%')order by JenisPasien"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
            dcJenisPasien.Text = ""
            dcKelas.SetFocus
            Exit Sub
        End If
        dcJenisPasien.BoundText = rs(0).value
        dcJenisPasien.Text = rs(1).value
        Call cmdCari_Click
    End If
End Sub

Private Sub dcJenisPasien_LostFocus()
    If dcJenisPasien.MatchedWithList = False Then dcJenisPasien.Text = "": Exit Sub 'dcKelas.SetFocus
'    strSQL = "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' and (JenisPasien LIKE '%" & dcJenisPasien.Text & "%')order by JenisPasien"
'    Call msubRecFO(rs, strSQL)
'    If rs.EOF = True Then
'        dcJenisPasien.Text = ""
'        dcKelas.SetFocus
'        Exit Sub
'    End If
'    dcJenisPasien.BoundText = rs(0).Value
'    dcJenisPasien.Text = rs(1).Value
'    Call cmdCari_Click
End Sub

Private Sub dcKelas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcKelas.MatchedWithList = True Then cmdCari.SetFocus
        strSQL = "SELECT KdKelas, DeskKelas FROM KelasPelayanan where StatusEnabled='1' and (DeskKelas = '" & dcKelas.Text & "')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
            dcKelas.Text = ""
            cmdCari.SetFocus
            Exit Sub
        End If
        dcKelas.BoundText = rs(0).value
        dcKelas.Text = rs(1).value
        Call cmdCari_Click
    End If
End Sub

Private Sub dcKelas_LostFocus()
    If dcKelas.MatchedWithList = False Then dcKelas.Text = "": Exit Sub ':cmdCari.SetFocus
'    strSQL = "SELECT KdKelas, DeskKelas FROM KelasPelayanan where StatusEnabled='1' and (DeskKelas LIKE '%" & dcKelas.Text & "%')"
'    Call msubRecFO(rs, strSQL)
'    If rs.EOF = True Then
'        dcKelas.Text = ""
'        cmdCari.SetFocus
'        Exit Sub
'    End If
'    dcKelas.BoundText = rs(0).Value
'    dcKelas.Text = rs(1).Value
'    Call cmdCari_Click
End Sub

Private Sub dcStatusPeriksa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcStatusPeriksa.MatchedWithList = True Then cmdCari.SetFocus
        strSQL = "SELECT KdStatusPeriksa, StatusPeriksa FROM StatusPeriksaPasien WHERE StatusEnabled='1' and (StatusPeriksa LIKE '%" & dcStatusPeriksa.Text & "%')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
            dcStatusPeriksa.Text = ""
            cmdCari.SetFocus
            Exit Sub
        End If
        dcStatusPeriksa.BoundText = rs(0).value
        dcStatusPeriksa.Text = rs(1).value
    End If
End Sub

Private Sub dcStatusPeriksa_LostFocus()
    If dcStatusPeriksa.MatchedWithList = True Then cmdCari.SetFocus
    strSQL = "SELECT KdStatusPeriksa, StatusPeriksa FROM StatusPeriksaPasien WHERE StatusEnabled='1' and (StatusPeriksa LIKE '%" & dcStatusPeriksa.Text & "%')"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = True Then
        dcStatusPeriksa.Text = ""
        cmdCari.SetFocus
        Exit Sub
    End If
    dcStatusPeriksa.BoundText = rs(0).value
    dcStatusPeriksa.Text = rs(1).value
End Sub

Private Sub dgDaftarPasienRJ_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgDaftarPasienRJ
    WheelHook.WheelHook dgDaftarPasienRJ
End Sub

Private Sub dgDaftarPasienRJ_DblClick()
    If optRujukan.value = True Then Exit Sub
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
        With fraInfoPembayaranTerakhir
            .Visible = True
            .Enabled = True

            .Left = (Me.Width - fraInfoPembayaranTerakhir.Width) / 2
            .Top = fraDaftar.Top
            .Height = 4200
            
            txtNomorPendaftaran.Text = dgDaftarPasienRJ.Columns("No. Registrasi").value
            txtCM.Text = dgDaftarPasienRJ.Columns("NoCM").value
            txtNmPasien.Text = dgDaftarPasienRJ.Columns("Nama Pasien").value
            If dgDaftarPasienRJ.Columns("JK").value = "P" Then
                txtJenisKelamin.Text = "Perempuan"
            Else
                txtJenisKelamin.Text = "Laki-Laki"
            End If

            txttahun.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
            txtBulan.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
            txtHari.Text = dgDaftarPasienRJ.Columns("UmurHari").value
            Call subLoadInfoStatusPembayaranAkhir
        End With

        fraPilih.Enabled = False
        fraDaftar.Enabled = False
        fraCari.Enabled = False
    
'    Set frmDaftarPasienRJ = Nothing
End Sub

Private Sub subLoadInfoStatusPembayaranAkhir()
On Error Resume Next
    strSQL = "select TotalBiaya,Deposit,TglBayar from V_StatusPembayaranTerakhir where NoPendaftaran='" & txtNomorPendaftaran.Text & "'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgInfoPembayaran.DataSource = rs
    With dgInfoPembayaran
        .Columns(0).Caption = "Total Biaya"
        .Columns(0).Width = 2000
'        .Columns(1).Caption = "Total Biaya Pelayanan"
'        .Columns(1).Width = 2000
        .Columns(1).Caption = "Total Pembayaran Deposit"
        .Columns(1).Width = 2000
        .Columns(3).Caption = "Tgl. Bayar"
        .Columns(3).Width = 2500
    End With
End Sub

Private Sub dgDaftarPasienRJ_HeadClick(ByVal ColIndex As Integer)
    Select Case ColIndex
        Case 0
            mstrFilter = " Order By NoPendaftaran"
        Case 1
            mstrFilter = " Order By NoCM"
        Case 2
            mstrFilter = " Order By [Nama Pasien]"
        Case 3
            mstrFilter = " Order By JK"
        Case 4
            mstrFilter = " Order By Umur"
        Case Else
            mstrFilter = ""
    End Select
    Call cmdCari_Click
End Sub

Private Sub dgDaftarPasienRJ_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdTP.SetFocus
End Sub

Private Sub dgDaftarPasienRJ_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error Resume Next
    lblJumData.Caption = "Data " & dgDaftarPasienRJ.Bookmark & "/" & dgDaftarPasienRJ.ApproxCount
End Sub


Private Sub dgDokter_Click()
    Set MyProperty = dgDokter
End Sub

Private Sub dgDokter_DblClick()
    Call dgDokter_KeyPress(13)
End Sub

Private Sub dgDokter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If intJmlDokter = 0 Then Exit Sub
        txtDokter.Text = dgDokter.Columns(1).value
        mstrKdDokter = dgDokter.Columns(0).value
        If mstrKdDokter = "" Then
            MsgBox "Pilih dulu Dokter yang akan menangani Pasien", vbCritical, "Validasi"
            txtDokter.Text = ""
            dgDokter.SetFocus
            Exit Sub
        End If
        cmdSimpanDokter.SetFocus
    End If
End Sub

Private Sub dgDokter_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        If dgDokter.Visible = False Then Exit Sub
        txtDokter.SetFocus
    End If
End Sub

Private Sub dtpAkhir_Change()
    On Error Resume Next
    dtpAkhir.MaxDate = Now
End Sub

Private Sub dtpAkhir_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdCari.SetFocus
End Sub

Private Sub dtpAwal_Change()
    On Error Resume Next
    dtpAwal.MaxDate = Now
End Sub

Private Sub dtpAwal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dtpAkhir.SetFocus
End Sub

Private Sub Form_Activate()
    Call centerForm(Me, MDIUtama)
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo hell
    Dim strCtrlKey As String
    strCtrlKey = (Shift + vbCtrlMask)
    Select Case KeyCode
        Case vbKeyF1
'            If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
'            mstrNoPen = dgDaftarPasienRJ.Columns("No. Registrasi").Value
'            If dgDaftarPasienRJ.Columns("JenisPasien") <> "UMUM" Then Call PostingHutangPenjaminPasien_AU("A")
'            frm_cetak_RincianBiaya.Show
            fmStatusRincian.Visible = True
            fraPilih.Enabled = False
            fraDaftar.Enabled = False
            fraCari.Enabled = False
        
            
        Case vbKeyF10
            If (dgDaftarPasienRJ.ApproxCount = 0) Or (optPasienPoliklinik.value = False) Then Exit Sub
'            If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
            mstrNoPen = dgDaftarPasienRJ.Columns("No. Registrasi").value
            If dgDaftarPasienRJ.Columns("JenisPasien") <> "UMUM" Then Call PostingHutangPenjaminPasien_AU("A")
            frm_cetak_RincianBiayaPenjamin.Show
            
        Case vbKeyF2
            If strCtrlKey = 4 Then
                'If optRujukan.Value = True Then MsgBox "Ubah Data Dokter Hanya Untuk Pasien Poli", vbInformation, "Medifirts2000 - Informasi": Exit Sub
                Call ubahDokter
            End If

        Case vbKeyZ
            If strCtrlKey = 4 Then
            If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
            mstrNoPen = dgDaftarPasienRJ.Columns("No. Registrasi")
            mdTglMasuk = Format(Now, "yyyy/MM/dd")
            noidentitas = dgDaftarPasienRJ.Columns("No Identitas Diri")
            With frmSuratKeterangan
                If noidentitas = "" Or noidentitas = "null" Or noidentitas = "NULL" Or noidentitas = "-" Then
                    .txtNoIdentitas.Enabled = True
                Else
                    .txtNoIdentitas.Enabled = False
                End If
             If optPasienPoliklinik.value = True Then
                 If dgDaftarPasienRJ.Columns("Dokter Pemeriksa").Text = "" Then
                     .dcDokterPenguji.Text = "-"
                 Else
                     .dcDokterPenguji.Text = dgDaftarPasienRJ.Columns("Dokter Pemeriksa").value
                 End If
             Else
                .dcDokterPenguji.Text = dgDaftarPasienRJ.Columns("Dokter Perujuk").value
             End If
            strSQL = "Select isnull(NIP,'-') as NIP from V_M_DataPegawaiNew where [Nama Lengkap] like '%" & .dcDokterPenguji.Text & "%'"
             Call msubRecFO(rs, strSQL)
             If rs.EOF = True Then
                 .txtNIP.Text = "-"
               Else
                 .txtNIP.Text = Left(rs("NIP"), 34)
             End If
             .Show
             End With
             
''                If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
''
''                mstrNoPen = dgDaftarPasienRJ.Columns("No. Registrasi")
''                mdTglMasuk = Format(Now, "yyyy/MM/dd")
''                With frmSuratKeterangan
''
''                If optPasienPoliklinik.Value = True Then
''                    .dcDokterPenguji.Text = dgDaftarPasienRJ.Columns("Dokter Pemeriksa").Value
''                Else
''                   .dcDokterPenguji.Text = dgDaftarPasienRJ.Columns("Dokter Perujuk").Value
''                End If
''               strSQL = "Select isnull(NIP,'-') as NIP from V_M_DataPegawaiNew where [Nama Lengkap] like '%" & .dcDokterPenguji.Text & "%'"
''                Call msubRecFO(rs, strSQL)
''                If rs.EOF = True Then
''                    .txtNIP.Text = "-"
''                  Else
'''                rs.Open "Select NIP from V_M_DataPegawaiNew where [Nama Lengkap] like '%" & .dcDokterPenguji.Text & "%'", dbConn, , adLockOptimistic
''                    .txtNIP.Text = rs("NIP")
''                End If
''                .Show
''                End With
            End If

        Case vbKeyQ
'            If strCtrlKey = 4 Then
'                If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
'
'                mstrNoPen = dgDaftarPasienRJ.Columns("No. Registrasi")
'                mdTglMasuk = Format(Now, "yyyy/MM/dd")
'                frmSuratKeteranganKeluhan.Show
'            End If

        Case vbKeyF3
            
            If strCtrlKey = 4 Then
                If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
                strPasien = "Lama"
                mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
                mstrNoCM = dgDaftarPasienRJ.Columns(1).value
                With frmPasienBaru
                    .Show
                    .txttahun.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
                    .txtBulan.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
                    .txtHari.Text = dgDaftarPasienRJ.Columns("UmurHari").value
                End With
                Exit Sub
            End If
            
            If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
            If strNNamaRuangan <> "Poliklinik COVID19" Then Exit Sub
            Call msubRecFO(rs, "SELECT NoIdentitas FROM Pasien WHERE NoCM = '" & dgDaftarPasienRJ.Columns("NoCM").value & "'")
            If IsNull(rs("NoIdentitas").value) = True Then
                MsgBox "Nomor Identitas pasien tidak ditemukan (belum diisi)." & vbNewLine & "Silahkan diisi dahulu.", vbExclamation
                Exit Sub
            Else
                If Trim(rs("NoIdentitas").value) = "" Or Trim(rs("NoIdentitas").value) = "-" Then
                    MsgBox "Nomor Identitas pasien tidak valid." & vbNewLine & "Silahkan cek kembali.", vbExclamation
                    Exit Sub
                End If
            End If
            'frmCetakHasilTesCovid19.SwabTest (dgDaftarPasienRJ.Columns("No. Registrasi").Text)
            frmCetakHasilTesCovid19.SwabTest2 (dgDaftarPasienRJ.Columns("No. Registrasi").Text)
            Exit Sub
            
            
        Case vbKeyF9
            frmCtkDaftarPasien.Show
                    
        Case vbKeyF4
            If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
            If strNNamaRuangan <> "Poliklinik COVID19" Then Exit Sub
            Call msubRecFO(rs, "SELECT NoIdentitas FROM Pasien WHERE NoCM = '" & dgDaftarPasienRJ.Columns("NoCM").value & "'")
            If IsNull(rs("NoIdentitas").value) = True Then
                MsgBox "Nomor Identitas pasien tidak ditemukan (belum diisi)." & vbNewLine & "Silahkan diisi dahulu.", vbExclamation
                Exit Sub
            Else
                If Trim(rs("NoIdentitas").value) = "" Or Trim(rs("NoIdentitas").value) = "-" Then
                    MsgBox "Nomor Identitas pasien tidak valid." & vbNewLine & "Silahkan cek kembali.", vbExclamation
                    Exit Sub
                End If
            End If
            frmCetakHasilTesCovid19.RapidTest (dgDaftarPasienRJ.Columns("No. Registrasi").Text)
        
        Case vbKeyF7
            If strNNamaRuangan <> "Poliklinik COVID19" Then Exit Sub
            If strCtrlKey = 4 Then
                If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
                Call msubRecFO(rs, "SELECT NoIdentitas FROM Pasien WHERE NoCM = '" & dgDaftarPasienRJ.Columns("NoCM").value & "'")
                If IsNull(rs("NoIdentitas").value) = True Then
                    MsgBox "Nomor Identitas pasien tidak ditemukan (belum diisi)." & vbNewLine & "Silahkan diisi dahulu.", vbExclamation
                    Exit Sub
                Else
                    If Trim(rs("NoIdentitas").value) = "" Or Trim(rs("NoIdentitas").value) = "-" Then
                        MsgBox "Nomor Identitas pasien tidak valid." & vbNewLine & "Silahkan cek kembali.", vbExclamation
                        Exit Sub
                    End If
                End If
                frmCetakHasilTesCovid19.TCMTest (dgDaftarPasienRJ.Columns("No. Registrasi").Text)
                Exit Sub
            End If
            
            If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
            Call msubRecFO(rs, "SELECT NoIdentitas FROM Pasien WHERE NoCM = '" & dgDaftarPasienRJ.Columns("NoCM").value & "'")
            If IsNull(rs("NoIdentitas").value) = True Then
                MsgBox "Nomor Identitas pasien tidak ditemukan (belum diisi)." & vbNewLine & "Silahkan diisi dahulu.", vbExclamation
                Exit Sub
            Else
                If Trim(rs("NoIdentitas").value) = "" Or Trim(rs("NoIdentitas").value) = "-" Then
                    MsgBox "Nomor Identitas pasien tidak valid." & vbNewLine & "Silahkan cek kembali.", vbExclamation
                    Exit Sub
                End If
            End If
            frmCetakHasilTesCovid19.SwabTest (dgDaftarPasienRJ.Columns("No. Registrasi").Text)
            'frmCetakHasilTesCovid19.SwabTest2 (dgDaftarPasienRJ.Columns("No. Registrasi").Text)
            
        Case vbKeyF5
            Call cmdCari_Click

        Case vbKeyF11
            If (dgDaftarPasienRJ.ApproxCount = 0) Or (optRujukan.value = False) Then Exit Sub

            Set rs = Nothing
            strSQL = "Select StatusPeriksa from PasienRujukan Where NoPendaftaran='" & dgDaftarPasienRJ.Columns(0).value & "' AND TglDirujuk='" & Format(dgDaftarPasienRJ.Columns(9).value, "yyyy/MM/dd HH:mm:ss") & "'"
            rs.Open strSQL, dbConn, adOpenForwardOnly, adLockOptimistic
            If rs(0).value = "Y" Then
                MsgBox "Pasien Sudah Diperiksa", vbInformation, "Validasi"
                Exit Sub
            End If
            If MsgBox("Apakah pasien sudah selesai diperiksa", vbQuestion + vbYesNo, "Medifirst2000 - Konfirmasi") = vbNo Then Exit Sub
            Set rs = Nothing
            strQuery = "Update PasienRujukan set StatusPeriksa='Y' where NoPendaftaran='" & dgDaftarPasienRJ.Columns(0).value & "' AND TglDirujuk='" & Format(dgDaftarPasienRJ.Columns(9).value, "yyyy/MM/dd HH:mm:ss") & "'"
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
            Set rs = Nothing
            Call cmdCari_Click
    End Select
    Exit Sub
hell:
    Screen.MousePointer = vbDefault
    Call msubPesanError
    Set rs = Nothing
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub Form_Load()
    On Error GoTo hell

    Call centerForm(Me, MDIUtama)
'    Call PlayFlashMovie(Me)
    If InStr(UCase(mstrNamaRuangan), "COVID") = 0 And InStr(UCase(mstrNamaRuangan), "CORONA") = 0 Then
        StatusBar1.Panels(10).Visible = False
        StatusBar1.Panels(11).Visible = False
        StatusBar1.Panels(12).Visible = False
        StatusBar1.Panels(13).Visible = False
    Else
        StatusBar1.Panels(10).Visible = True
        StatusBar1.Panels(11).Visible = True
        StatusBar1.Panels(12).Visible = True
        StatusBar1.Panels(13).Visible = True
    End If
    mblnFormDaftarPasienRJ = True
    dtpAwal.value = Format(Now, "dd MMM yyyy 00:00:00")
    dtpAkhir.value = Format(Now, "dd MMM yyyy 23:59:59")

    Call subLoadDcSource

    optPasienPoliklinik.Caption = "Pasien " + strNNamaRuangan
    optPasienPoliklinik.value = True

    mblnForm = True

    strSQL = "Select KdRuangan from Ruangan WHERE NamaRuangan LIKE '%Gigi%'"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
        For i = 1 To rs.RecordCount
            If mstrKdRuangan = rs(0).value Then cmdOdonto.Visible = True Else cmdOdonto.Visible = False
            If mstrKdRuangan = rs(0).value Then GoTo Out_
            rs.MoveNext
        Next i
Out_:
    End If

    strSQL = "Select KdRuangan from Ruangan WHERE NamaRuangan LIKE '%Mata%'"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
        For i = 1 To rs.RecordCount
            If mstrKdRuangan = rs(0).value Then cmdAnamnesa.Visible = True Else cmdAnamnesa.Visible = False
            If mstrKdRuangan = rs(0).value Then GoTo OutJuga_
            rs.MoveNext
        Next i
OutJuga_:
    End If

    strSQLx = "Select Value from SettingGlobal where Prefix in('KdRuanganCetakMCU')"
    Call msubRecFO(rsx, strSQLx)
    
    strSQL = "Select * from Ruangan WHERE NamaRuangan LIKE '%Rehab%' or NamaRuangan LIKE '%Umum%'or NamaRuangan LIKE '%Check%' and KdRuangan<>'rsx(0)'"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
        For i = 1 To rs.RecordCount
            If mstrKdRuangan = rs(0).value Then cmdNapza.Enabled = True Else cmdNapza.Visible = False
            If mstrKdRuangan = rs(0).value Then GoTo OutNapsa_
            rs.MoveNext
        Next i
OutNapsa_:
    End If
    
    strSQLx = "Select Value from SettingGlobal where Prefix in('KdRuanganCetakMCU')"
    Call msubRecFO(rsx, strSQLx)
    If rsx(0) <> mstrKdRuangan Then
    
        StatusBar1.Panels(8).Visible = False
    End If
    
    
    Call cmdCari_Click
    Exit Sub
hell:
    Call msubPesanError
    Set rs = Nothing
End Sub

Sub SetGridPasienRJ()
 With dgDaftarPasienRJ
        .Columns(0).Width = 1200
        .Columns(0).Caption = "No. Registrasi"
        .Columns(1).Width = 1000
        .Columns(1).Alignment = dbgCenter
        .Columns(2).Width = 2000
        .Columns(3).Width = 300
        .Columns(4).Width = 1000
        .Columns(5).Width = 0
        .Columns(6).Width = 0
        .Columns(7).Width = 1000
        .Columns(8).Width = 500
        .Columns(9).Width = 1900
        .Columns(10).Width = 2300
        .Columns(11).Width = 600
        .Columns(12).Width = 0
        .Columns(13).Width = 0
        .Columns(14).Width = 0
        .Columns(15).Width = 0
        .Columns(16).Width = 0
        .Columns(17).Width = 0
        .Columns(18).Width = 0
        .Columns(19).Width = 3500
        .Columns(20).Width = 0
        .Columns(21).Width = 0
        .Columns(22).Width = 1200
        .Columns(23).Width = 0
        .Columns(24).Width = 0
        .Columns(25).Width = 0
        .Columns(26).Width = 0
        .Columns(27).Width = 0
        If chkPasienSudahBayar.value = 1 Then
            .Columns(28).Width = 0
            .Columns(29).Width = 1300
        Else
            .Columns(28).Width = 1300
        End If

    End With
End Sub

Sub SetGridOrderEResep()
    With dgOrderResep
        .Columns(0).Width = 1100
        .Columns(1).Width = 1100
        .Columns(2).Width = 1200
        .Columns(3).Width = 3500
        .Columns(4).Width = 1200
        .Columns(4).Alignment = dbgCenter
        .Columns(5).Width = 0
    End With
End Sub

Sub SetGridPasienKonsul()
    With dgDaftarPasienRJ
        .Columns(0).Width = 1150
        .Columns(0).Caption = "No. Registrasi"
        .Columns(1).Width = 1000
        .Columns(1).Alignment = dbgCenter
        .Columns(2).Width = 1800
        .Columns(3).Width = 300
        .Columns(4).Width = 1400
        .Columns(5).Width = 2400
        .Columns(6).Width = 1700
        .Columns(7).Width = 0
        .Columns(8).Width = 2400
        .Columns(9).Width = 1580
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
        .Columns(20).Width = 3500
        .Columns(21).Width = 0
        .Columns(22).Width = 0
        .Columns(23).Width = 0
        .Columns(24).Width = 0
        .Columns(25).Width = 0
        .Columns(26).Width = 800
        .Columns(27).Width = 0
    End With
End Sub
Sub SetGridPasienKonsul2()
    With dgDaftarPasienRJrujukan
        .Columns(0).Width = 1150
        .Columns(0).Caption = "No. Registrasi"
        .Columns(1).Width = 750
        .Columns(1).Alignment = dbgCenter
        .Columns(2).Width = 1800
        .Columns(3).Width = 300
        .Columns(4).Width = 1400
        .Columns(5).Width = 2400
        .Columns(6).Width = 1700
        .Columns(7).Width = 0
        .Columns(8).Width = 2400
        .Columns(9).Width = 1580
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
        .Columns(20).Width = 5500
        .Columns(21).Width = 0
        .Columns(22).Width = 2000
        .Columns(23).Width = 2000
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
    mblnFormDaftarPasienRJ = False
    mblnForm = False
End Sub

Private Sub mnuIRBS_Click()
    On Error GoTo hell
    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    mstrNoPen = dgDaftarPasienRJ.Columns(0).value
    frm_cetak_RincianBiaya.Show
    Exit Sub
hell:
End Sub

Private Sub mnuSDokter_Click()
    On Error GoTo errLoad

    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    With fraDokterP
        .Left = (Me.Width - .Width) / 2
        .Top = fraDaftar.Top
        .Visible = True
        .Enabled = True
    End With

    fraPilih.Enabled = False
    fraDaftar.Enabled = False
    fraCari.Enabled = False
    txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns(0).value
    txtNoCM.Text = dgDaftarPasienRJ.Columns(1).value
    txtNamaPasien.Text = dgDaftarPasienRJ.Columns("Nama Pasien").value
    If dgDaftarPasienRJ.Columns("JK").value = "P" Then
        txtJK.Text = "Perempuan"
    Else
        txtJK.Text = "Laki-Laki"
    End If
    txtPoli.Text = dgDaftarPasienRJ.Columns("Ruangan").value
    txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
    txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
    txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
    dTglMasuk = dgDaftarPasienRJ.Columns("TglMasuk").value
    txtTglPeriksa.Text = Format(dTglMasuk, "dd MMMM yyyy HH:mm:ss")
    mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value
    txtDokter.Text = ""
    txtDokter.SetFocus
    txtPrevDokter.Text = dgDaftarPasienRJ.Columns("Dokter Pemeriksa").value
    mstrKdSubInstalasi = dgDaftarPasienRJ.Columns("KdSubInstalasi").value

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub optPasienPoliklinik_Click()
    On Error GoTo errLoad
    StatusBar1.Panels(5).Visible = False
    StatusBar1.Panels(7).Visible = False
    StatusBar1.Panels(2).Visible = True
    Call AturStatusBar
    lblStatusPeriksa.Visible = False
    'dcStatusPeriksa.Visible = True
    dcStatusPeriksa.Text = ""
    'dcJenisPasien.Visible = True
    dcKelas.Visible = False
    Call cmdCari_Click
    cmdBatalPeriksa.Visible = True
    optPasienPoliklinik.SetFocus
    cmdPasienPulangRJ.Visible = True
    lblruangperujuk.Visible = False
    DcRuangPerujuk.Visible = False
    Exit Sub
errLoad:
End Sub

Private Sub optPasienPoliklinik_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dcJenisPasien.SetFocus
End Sub
Private Sub AturStatusBar()
On Error Resume Next
    If optPasienPoliklinik.value = True Then
        StatusBar1.Panels(1).Width = "2600,5357"
        StatusBar1.Panels(2).Width = "3100,5357"
        StatusBar1.Panels(3).Width = "4100,5357"
'        StatusBar1.Panels(5).Width = "3100,5357"
        StatusBar1.Panels(6).Width = "4100,5357"
        StatusBar1.Panels(7).Width = "3100,5357"
    Else
'        StatusBar1.Panels(2).Width = "5500,2208"
        StatusBar1.Panels(1).Width = "2600,5357"
        StatusBar1.Panels(3).Width = "4100,5357"
        StatusBar1.Panels(5).Width = "3100,5357"
        StatusBar1.Panels(6).Width = "4100,5357"
        StatusBar1.Panels(7).Width = "3100,5357"
    
    End If
End Sub
Private Sub optRujukan_Click()
'    StatusBar1.Panels(5).Visible = True
    StatusBar1.Panels(7).Visible = True
    StatusBar1.Panels(2).Visible = False
    Call AturStatusBar
    lblStatusPeriksa.Visible = True
    'dcStatusPeriksa.Visible = True
    'dcJenisPasien.Visible = True
    dcJenisPasien.Text = ""
    dcKelas.Visible = False
    dcKelas.Text = ""
    Call subLoadDcSource
    Call cmdCari_Click
    cmdBatalPeriksa.Visible = False
    optRujukan.SetFocus
    cmdPasienPulangRJ.Visible = False
    lblruangperujuk.Visible = True
    DcRuangPerujuk.Visible = True

End Sub

Private Sub optRujukan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dcStatusPeriksa.SetFocus
End Sub

Private Sub Timer1_Timer()
Call cmdCari_Click2

    '===============Untuk Menampilkan MsgBox Resep Baru dan Memutar Lagu
    strSQL10 = "select top 50 * from V_DaftarPasienKonsul2 where jenispasien like '%" & dcJenisPasien.Text & "%' and [ruangan perujuk] like '%" & DcRuangPerujuk.Text & "%' and ( [Nama Pasien] like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and KdRuanganTujuan='" & strNKdRuangan & "' and TglDirujuk between '" & Format(dtpAwal.value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.value, "yyyy/MM/dd HH:mm:59") & "' AND StatusPeriksa ='Belum' AND JenisPasien LIKE '%" & dcJenisPasien.Text & "%'" & strFilterKelas & mstrFilter & " "
    Call msubRecFO(rs2, strSQL10)

    If rs2.EOF = False And optRujukan.value = False Then
'    If lblJumData0.Caption < lblJumData01.Caption Then
'        WindowsMediaPlayer1.URL = App.Path & "\Sound\bel.mp3"
'        WindowsMediaPlayer1.Controls.Play
'        FormNotifikasi.Show ' INI KALAU MAU NOTIFNYA CUMA FORM DOANG DI KANAN BAWAH
        Dim haha As Integer
        haha = MsgBox("Ada Pasien Rujukan", vbInformation + vbDefaultButton1)
    Else

    End If
   '====================================================================
End Sub

Private Sub cmdCari_Click2()
On Error GoTo errTampilkan
    If IsNumeric(lblJumData01.Caption) = False Then
        lblJumData01.Caption = 0
    End If
'    lblJumData0.Caption = lblJumData01.Caption 'Sebelum
    

    Call cmdCariRujukan_Click
'    lblJumData01.Caption = dgDaftarPasienRJ.ApproxCount 'Setelah
    lblJumData01.Caption = dgDaftarPasienRJrujukan.ApproxCount 'Setelah

'    lblJumData.Caption = "Data " & dgDaftarPasienRJ.Bookmark & "/" & dgDaftarPasienRJ.ApproxCount
   
    lblJumDataRujukan.Caption = "Data " & dgDaftarPasienRJrujukan.Bookmark & "/" & dgDaftarPasienRJrujukan.ApproxCount
Exit Sub
errTampilkan:
End Sub

Public Sub cmdCariRujukan_Click()
    On Error GoTo errLoad
    Dim asql As String

    lblJumData.Caption = "Data 0/0"
    mstrFilter = ""
    strFilterKelas = ""
    If dcKelas.Text = "" Then strFilterKelas = "AND Kelas LIKE '%" & dcKelas.Text & "%'" Else strFilterKelas = "AND Kelas = '" & dcKelas.Text & "'"
    
    
        Set rs = Nothing
'        strSQL = "select top 50 * from V_DaftarPasienKonsul where ([Nama Pasien] like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and KdRuanganTujuan='" & strNKdRuangan & "' and TglDirujuk between '" & Format(dtpAwal.Value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.Value, "yyyy/MM/dd HH:mm:59") & "' AND StatusPeriksa = '" & dcStatusPeriksa.Text & "' AND JenisPasien LIKE '%" & dcJenisPasien.Text & "%' AND Kelas LIKE '%" & dcKelas.Text & "%'" & mstrFilter & " "
        strSQL = "select top 50 * from V_DaftarPasienKonsul where ([Nama Pasien] like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and KdRuanganTujuan='" & strNKdRuangan & "' and TglDirujuk between '" & Format(dtpAwal.value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.value, "yyyy/MM/dd HH:mm:59") & "' AND StatusPeriksa = 'Belum' AND JenisPasien LIKE '%" & dcJenisPasien.Text & "%'" & strFilterKelas & mstrFilter & " "
        rs.Open strSQL, dbConn, adOpenStatic, adLockOptimistic
        Set dgDaftarPasienRJrujukan.DataSource = rs
        Call SetGridPasienKonsul2
   
    lblJumDataRujukan.Caption = "Data 0/" & rs.RecordCount
    Exit Sub
errLoad:
    Call msubPesanError
    Set rs = Nothing
End Sub

Private Sub txtBln_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtHr.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtDokter_Change()
    strFilterDokter = "WHERE NamaDokter like '%" & txtDokter.Text & "%'"
    mstrKdDokter = ""
    Call subLoadDokter
End Sub

Private Sub txtDokter_GotFocus()
    If txtDokter.Text = "" Then strFilterDokter = ""
    Call subLoadDokter
End Sub

Private Sub txtDokter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If intJmlDokter = 0 Then Exit Sub
        dgDokter.SetFocus
    End If
    If KeyAscii = 39 Then KeyAscii = 0
    Call SetKeyPressToChar(KeyAscii)
End Sub

Public Sub subLoadFormTP()
    On Error GoTo hell

    If dgDaftarPasienRJ.ApproxCount = 0 Then Exit Sub
    

    mstrNoPen = dgDaftarPasienRJ.Columns(0).value
    mstrNoCM = dgDaftarPasienRJ.Columns(1).value
    If optPasienPoliklinik.value = True Then
        strSQL = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Pemeriksa") & "'"
    Else
        'strSQL = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Perujuk") & "'"
        'Dokter Perujuk di bagian tambah konsul harus memakai dokter yang periksa pada ruangan bukan dokter yg awal -sr
        strSQL = "SELECT IdPegawai FROM DataPegawai WHERE NamaLengkap = '" & dgDaftarPasienRJ.Columns("Dokter Pemeriksaan") & "'"
    End If
    msubRecFO rs, strSQL
    If optPasienPoliklinik.value = True Then
        mstrKdDokter = rs(0).value
        mstrNamaDokter = dgDaftarPasienRJ.Columns("Dokter Pemeriksa")
    Else
        'mstrKdDokter = ""
        'mstrNamaDokter = ""
        mstrKdDokter = rs(0).value
        mstrNamaDokter = dgDaftarPasienRJ.Columns("Dokter Pemeriksaan")
        'mstrKdDokter = rs(0).Value
        'mstrNamaDokter = dgDaftarPasienRJ.Columns("Dokter Perujuk")
    End If
    
    strSQL = "SELECT KdKelompokPasien, IdPenjamin FROM V_KelasTanggunganPenjamin WHERE (NoPendaftaran = '" & mstrNoPen & "')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
'            mstrkdkolompokpasien = rs("KdKelompokPasien").Value
            mstrKdJenisPasien = rs("KdKelompokPasien").value
            mstrKdPenjaminPasien = IIf(IsNull(rs("IdPenjamin")), "2222222222", rs("IdPenjamin"))
        End If
'    mstrkdkolompokpasien = dgDaftarPasienRJ.Columns("KdKelompokPasien")
    With frmTransaksiPasien
        .Show
        Me.Enabled = False
        strSQL = "select value from settingGlobal where prefix='KdRuanganECG' and value ='" & mstrKdRuangan & "'"
        Call msubRecFO(rs, strSQL)
        If (rs.EOF) Then
            .sstTP.TabVisible(10) = False
            .sstTP.TabVisible(11) = False
        End If
        .txtNoPendaftaran.Text = dgDaftarPasienRJ.Columns(0).value
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = dgDaftarPasienRJ.Columns(2).value
        If dgDaftarPasienRJ.Columns(3).value = "L" Then
            .txtSex.Text = "Laki-Laki"
        Else
            .txtSex.Text = "Perempuan"
        End If
        .txtThn.Text = dgDaftarPasienRJ.Columns("UmurTahun").value
        .txtBln.Text = dgDaftarPasienRJ.Columns("UmurBulan").value
        .txtHr.Text = dgDaftarPasienRJ.Columns("UmurHari").value
        .txtKls.Text = dgDaftarPasienRJ.Columns("Kelas").value
        If optPasienPoliklinik.value = True Then
            .txtJenisPasien.Text = dgDaftarPasienRJ.Columns("JenisPasien").value
        Else
            .txtJenisPasien.Text = dgDaftarPasienRJ.Columns(10).value
        End If
        If optRujukan.value = True Then
            .txtTglDaftar.Text = dgDaftarPasienRJ.Columns(16).value
            mdTglMasuk = dgDaftarPasienRJ.Columns(16).value
            mstrKdKelas = dgDaftarPasienRJ.Columns(17).value
            mstrKelas = dgDaftarPasienRJ.Columns(18).value
            mstrKdSubInstalasi = dgDaftarPasienRJ.Columns(21).value

        Else
            .txtTglDaftar.Text = dgDaftarPasienRJ.Columns(9).value
            mdTglMasuk = dgDaftarPasienRJ.Columns(9).value
            mstrKdKelas = dgDaftarPasienRJ.Columns(16).value
            mstrKelas = dgDaftarPasienRJ.Columns(8).value
            mstrKdSubInstalasi = dgDaftarPasienRJ.Columns(17).value
        End If
        mdTglRujuk = dgDaftarPasienRJ.Columns(9).value

'        strSQL = "SELECT KdKelompokPasien, IdPenjamin FROM V_KelasTanggunganPenjamin WHERE (NoPendaftaran = '" & mstrNoPen & "')"
'        Call msubRecFO(rs, strSQL)
'        If rs.EOF = False Then
'            mstrKdJenisPasien = rs("KdKelompokPasien").Value
'            mstrKdPenjaminPasien = IIf(IsNull(rs("IdPenjamin")), "2222222222", rs("IdPenjamin"))
'        End If

    End With
    Exit Sub
hell:
    Call msubPesanError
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

'Store procedure untuk mengubah dokter perujuk menjadi dokter pemeriksa
Private Function sp_UbahDokterPerujuk() As Boolean
    On Error GoTo hell
    sp_UbahDokterPerujuk = True
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, mstrKdDokter)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dTglMasuk, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .ActiveConnection = dbConn
        .CommandText = "dbo.Update_DokterPemeriksaRJRujukan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam proses penyimpanan data", vbCritical, "Validasi"
            sp_UbahDokterPerujuk = False
        Else
            MsgBox "Ubah dokter pemeriksa selesai", vbInformation, "Informasi"
            Call Add_HistoryLoginActivity("Update_DokterPemeriksaRJRujukan")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    Exit Function
hell:
    Call msubPesanError("Update_DokterPemeriksaRJRujukan")
    sp_UbahDokterPerujuk = False
    Set dbcmd = Nothing
End Function

'Store procedure untuk menghapus orderan E-Resep pasien
Private Function sp_DeletedEresepPasien() As Boolean
    On Error GoTo hell
    sp_DeletedEresepPasien = True
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoOrder", adChar, adParamInput, 10, dgOrderResep.Columns("NO. ORDER").value)
        .Parameters.Append .CreateParameter("idDeleted", adChar, adParamInput, 10, strIDPegawai)
        .Parameters.Append .CreateParameter("NamaPC", adVarChar, adParamInput, 100, ws1.LocalHostName)
        .Parameters.Append .CreateParameter("IPDeleted", adVarChar, adParamInput, 50, ws1.LocalIP)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Del_OrderResepOA"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam proses penyimpanan data", vbCritical, "Validasi"
            sp_DeletedEresepPasien = False
        Else
            MsgBox "Delete Order E-Resep Berhasil", vbInformation, "Informasi"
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


'Store procedure untuk mengisi registrasi pasien
Private Function sp_UbahDokter() As Boolean
    On Error GoTo hell
    sp_UbahDokter = True
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, mstrKdDokter)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dTglMasuk, "yyyy-MM-dd HH:mm:ss"))

        .ActiveConnection = dbConn
        .CommandText = "dbo.Update_DokterPemeriksaRJ"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam proses penyimpanan data", vbCritical, "Validasi"
            sp_UbahDokter = False
        Else
            MsgBox "Ubah dokter pemeriksa selesai", vbInformation, "Informasi"
            Call Add_HistoryLoginActivity("Update_DokterPemeriksaRJ")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    Exit Function
hell:
    Call msubPesanError("sp_UbahDokter")
    sp_UbahDokter = False
    Set dbcmd = Nothing
End Function

Private Sub txtHr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPoli.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtJK_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToChar(KeyAscii)
    If KeyAscii = 13 Then txtThn.SetFocus
End Sub

Private Sub txtNamaPasien_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToChar(KeyAscii)
    If KeyAscii = 13 Then txtJK.SetFocus
End Sub

Private Sub TxtNoCM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNamaPasien.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtNoPendaftaran_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then txtNoCM.SetFocus
End Sub

Private Sub txtParameter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then
        Call cmdCari_Click
        txtParameter.SetFocus
    End If
End Sub

Private Sub subLoadDcSource()
    On Error GoTo errLoad

    Call msubDcSource(dcStatusPeriksa, rs, "SELECT KdStatusPeriksa, StatusPeriksa FROM StatusPeriksaPasien WHERE StatusEnabled='1'")
    If rs.EOF = False Then dcStatusPeriksa.BoundText = rs(0).value
    Call msubDcSource(dcJenisPasien, rs, "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' order by JenisPasien")
    Call msubDcSource(dcKelas, rs, "SELECT KdKelas, DeskKelas FROM KelasPelayanan where StatusEnabled='1'")
    Call msubDcSource(DcRuangPerujuk, rs, "select * from Ruangan where KdInstalasi in ('02','03') order by NamaRuangan")

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtPoli_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTglPeriksa.SetFocus
    Call SetKeyPressToChar(KeyAscii)
End Sub

Private Sub txtPrevDokter_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then
        If dgDokter.Visible = False Then Exit Sub
        dgDokter.SetFocus
    End If
End Sub

Private Sub txtPrevDokter_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToChar(KeyAscii)
End Sub

Private Sub txtTglPeriksa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPrevDokter.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtThn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtBln.SetFocus
    Call SetKeyPressToNumber(KeyAscii)
End Sub

