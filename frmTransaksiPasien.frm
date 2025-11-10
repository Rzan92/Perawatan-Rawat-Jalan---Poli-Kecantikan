VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmTransaksiPasien 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Transaksi Pelayanan Pasien"
   ClientHeight    =   9240
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   18810
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTransaksiPasien.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9240
   ScaleWidth      =   18810
   Begin VB.Frame Frame1 
      Caption         =   "Pelayanan Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7095
      Left            =   0
      TabIndex        =   53
      Top             =   2040
      Width           =   18735
      Begin VB.Frame Frame2 
         Height          =   720
         Left            =   4920
         TabIndex        =   203
         Top             =   6000
         Width           =   3135
         Begin VB.CheckBox chkBelumBayar 
            Caption         =   "Status Bayar Pasien"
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
            Left            =   0
            TabIndex        =   206
            Top             =   0
            Width           =   1935
         End
         Begin VB.OptionButton optBelumBayar 
            Caption         =   "Belum Bayar"
            Enabled         =   0   'False
            Height          =   255
            Left            =   360
            TabIndex        =   205
            Top             =   360
            Width           =   1335
         End
         Begin VB.OptionButton optSudahBayar 
            Caption         =   "Sudah Bayar"
            Enabled         =   0   'False
            Height          =   255
            Left            =   1680
            TabIndex        =   204
            Top             =   360
            Width           =   1335
         End
      End
      Begin VB.CommandButton cmdUp 
         Caption         =   "&First"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   14160
         TabIndex        =   199
         Top             =   6000
         Width           =   1095
      End
      Begin VB.CommandButton cmdPrevious 
         Caption         =   "&Previous"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   15240
         TabIndex        =   198
         Top             =   6000
         Width           =   1095
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "&Next"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   16320
         TabIndex        =   197
         Top             =   6000
         Width           =   1095
      End
      Begin VB.CommandButton cmdDown 
         Caption         =   "&Last"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   17400
         TabIndex        =   196
         Top             =   6000
         Width           =   1095
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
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
         Left            =   14160
         TabIndex        =   41
         Top             =   6600
         Width           =   4335
      End
      Begin VB.TextBox txtGrandTotal 
         Alignment       =   1  'Right Justify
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
         Height          =   375
         Left            =   120
         TabIndex        =   40
         Top             =   6240
         Width           =   4575
      End
      Begin TabDlg.SSTab sstTP 
         Height          =   5535
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   18495
         _ExtentX        =   32623
         _ExtentY        =   9763
         _Version        =   393216
         Tabs            =   14
         Tab             =   9
         TabsPerRow      =   14
         TabHeight       =   1323
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Pe&layanan Tindakan"
         TabPicture(0)   =   "frmTransaksiPasien.frx":0CCA
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Label1"
         Tab(0).Control(1)=   "Label16"
         Tab(0).Control(2)=   "Label39"
         Tab(0).Control(3)=   "txtjumlahhapus"
         Tab(0).Control(4)=   "frmUsPassPelayananTindakan"
         Tab(0).Control(5)=   "dgTindakan"
         Tab(0).Control(6)=   "cmdTambahPT"
         Tab(0).Control(7)=   "cmdHapusDataPT"
         Tab(0).Control(8)=   "txtTindakanTotal"
         Tab(0).Control(9)=   "cmdUbahPT"
         Tab(0).Control(10)=   "cmdUbahDataPelayanan"
         Tab(0).Control(11)=   "dcJenisTindakan"
         Tab(0).Control(12)=   "fraketerangan"
         Tab(0).Control(13)=   "fraDokterP"
         Tab(0).ControlCount=   14
         TabCaption(1)   =   "Pemakaian &Obat && Alkes"
         TabPicture(1)   =   "frmTransaksiPasien.frx":0CE6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "frmUsPassOA"
         Tab(1).Control(1)=   "cmdReturObat"
         Tab(1).Control(2)=   "fraRiwayatResep"
         Tab(1).Control(3)=   "cmdRiwayatResep"
         Tab(1).Control(4)=   "dgAlergi"
         Tab(1).Control(5)=   "chkAlergi"
         Tab(1).Control(6)=   "cmdUbahOA"
         Tab(1).Control(7)=   "picEditQuanttyBarang"
         Tab(1).Control(8)=   "cmdEditData"
         Tab(1).Control(9)=   "txtAlkesTotal"
         Tab(1).Control(10)=   "cmdHapusDataPOA"
         Tab(1).Control(11)=   "cmdTambahPOA"
         Tab(1).Control(12)=   "dgObatAlkes"
         Tab(1).Control(13)=   "Label41"
         Tab(1).Control(14)=   "Label2"
         Tab(1).ControlCount=   15
         TabCaption(2)   =   "Riwayat Catatan Klinis"
         TabPicture(2)   =   "frmTransaksiPasien.frx":0D02
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "dgCatatanKlinis"
         Tab(2).Control(1)=   "cmdHapusCatataKlinis"
         Tab(2).Control(2)=   "cmdTambahCatatanKlinis"
         Tab(2).Control(3)=   "cmdKehamilandanKB"
         Tab(2).Control(4)=   "cmdUbahCatatanKlinis"
         Tab(2).Control(5)=   "frmUsPassRiwayatCK"
         Tab(2).ControlCount=   6
         TabCaption(3)   =   "Riwayat Catatan Medis"
         TabPicture(3)   =   "frmTransaksiPasien.frx":0D1E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "frmUsPassRiwayatCM"
         Tab(3).Control(1)=   "cmdUbahCatatanMedis"
         Tab(3).Control(2)=   "cmdCetakCatatanMedis"
         Tab(3).Control(3)=   "cmdTambahCatatanMedis"
         Tab(3).Control(4)=   "cmdHapusCatatanMedis"
         Tab(3).Control(5)=   "dgCatatanMedis"
         Tab(3).ControlCount=   6
         TabCaption(4)   =   "Riwayat &Diagnosa"
         TabPicture(4)   =   "frmTransaksiPasien.frx":0D3A
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "dgRiwayatDiagnosa"
         Tab(4).Control(1)=   "cmdCetakDiagnosa"
         Tab(4).Control(2)=   "cmdTambahDiagnosa"
         Tab(4).Control(3)=   "cmdDelDiagnosa"
         Tab(4).Control(4)=   "cmdICD9"
         Tab(4).Control(5)=   "chkTampil"
         Tab(4).Control(6)=   "frmUsPassRiwayatDiagnosa"
         Tab(4).ControlCount=   7
         TabCaption(5)   =   "Riwayat Tindakan Medis"
         TabPicture(5)   =   "frmTransaksiPasien.frx":0D56
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "dgRiwayatOperasi"
         Tab(5).Control(1)=   "cmdHapusTM"
         Tab(5).Control(2)=   "cmdTambahTM"
         Tab(5).Control(3)=   "frmUsPassRiwayatTM"
         Tab(5).ControlCount=   4
         TabCaption(6)   =   "Riwayat Konsul"
         TabPicture(6)   =   "frmTransaksiPasien.frx":0D72
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "LblJumData"
         Tab(6).Control(1)=   "dgKonsul"
         Tab(6).Control(2)=   "cmdHapusKonsul"
         Tab(6).Control(3)=   "cmdTambahKonsul"
         Tab(6).Control(4)=   "fraOrder"
         Tab(6).Control(5)=   "frmUsPassRiwayatKonsul"
         Tab(6).Control(6)=   "cmdCetak"
         Tab(6).ControlCount=   7
         TabCaption(7)   =   "Riwayat Kecelakaan"
         TabPicture(7)   =   "frmTransaksiPasien.frx":0D8E
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "frmUsPassRiwayatKecelakaan"
         Tab(7).Control(1)=   "dgKecelakaan"
         Tab(7).ControlCount=   2
         TabCaption(8)   =   "Riwayat Peme&riksaan"
         TabPicture(8)   =   "frmTransaksiPasien.frx":0DAA
         Tab(8).ControlEnabled=   0   'False
         Tab(8).Control(0)=   "frmUsPassRiwayatPemeriksaan"
         Tab(8).Control(1)=   "cmdCetakRP"
         Tab(8).Control(2)=   "chkRP"
         Tab(8).Control(3)=   "dgRiwayatPemeriksaan"
         Tab(8).ControlCount=   4
         TabCaption(9)   =   "Riwayat Hasil Penunjang"
         TabPicture(9)   =   "frmTransaksiPasien.frx":0DC6
         Tab(9).ControlEnabled=   -1  'True
         Tab(9).Control(0)=   "dgHasilPemeriksaan"
         Tab(9).Control(0).Enabled=   0   'False
         Tab(9).Control(1)=   "cmdCetakHasilPemeriksaan"
         Tab(9).Control(1).Enabled=   0   'False
         Tab(9).Control(2)=   "cmdCetakResume"
         Tab(9).Control(2).Enabled=   0   'False
         Tab(9).Control(3)=   "frmUsPassRiwayatHasilPenunjang"
         Tab(9).Control(3).Enabled=   0   'False
         Tab(9).Control(4)=   "cmdHasilRad"
         Tab(9).Control(4).Enabled=   0   'False
         Tab(9).Control(5)=   "cmdCetakResumeNew"
         Tab(9).Control(5).Enabled=   0   'False
         Tab(9).Control(6)=   "cmdHasilLabPA"
         Tab(9).Control(6).Enabled=   0   'False
         Tab(9).ControlCount=   7
         TabCaption(10)  =   "Pemeriksaan ECG"
         TabPicture(10)  =   "frmTransaksiPasien.frx":0DE2
         Tab(10).ControlEnabled=   0   'False
         Tab(10).Control(0)=   "cmdPreview"
         Tab(10).ControlCount=   1
         TabCaption(11)  =   "Rekap ECG"
         TabPicture(11)  =   "frmTransaksiPasien.frx":0DFE
         Tab(11).ControlEnabled=   0   'False
         Tab(11).Control(0)=   "Command1"
         Tab(11).Control(1)=   "dgDataEkg"
         Tab(11).ControlCount=   2
         TabCaption(12)  =   "Riwayat Pembatalan Pelayanan"
         TabPicture(12)  =   "frmTransaksiPasien.frx":0E1A
         Tab(12).ControlEnabled=   0   'False
         Tab(12).Control(0)=   "DataGrid1"
         Tab(12).ControlCount=   1
         TabCaption(13)  =   "Riwayat Hasil Laboratorium"
         TabPicture(13)  =   "frmTransaksiPasien.frx":0E36
         Tab(13).ControlEnabled=   0   'False
         Tab(13).Control(0)=   "fraHasil"
         Tab(13).ControlCount=   1
         Begin VB.CommandButton cmdHasilLabPA 
            Caption         =   "Hasil Lab Patology"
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
            Left            =   11520
            TabIndex        =   220
            Top             =   4080
            Width           =   1815
         End
         Begin VB.Frame fraDokterP 
            Caption         =   "Dokter pemeriksa "
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3615
            Left            =   -69840
            TabIndex        =   74
            Top             =   720
            Visible         =   0   'False
            Width           =   9135
            Begin VB.TextBox txtDokter 
               Appearance      =   0  'Flat
               Height          =   330
               Left            =   120
               TabIndex        =   77
               Top             =   720
               Width           =   3375
            End
            Begin VB.CommandButton cmdBatalDokter 
               Caption         =   "&Tutup"
               Height          =   375
               Left            =   7320
               TabIndex        =   76
               Top             =   3120
               Width           =   1695
            End
            Begin VB.CommandButton cmdSimpanDokter 
               BackColor       =   &H00FFFFFF&
               Caption         =   "&Simpan"
               Height          =   375
               Left            =   5400
               TabIndex        =   75
               Top             =   3120
               Width           =   1815
            End
            Begin MSDataGridLib.DataGrid dgDokter 
               Height          =   1935
               Left            =   120
               TabIndex        =   78
               Top             =   1080
               Width           =   8895
               _ExtentX        =   15690
               _ExtentY        =   3413
               _Version        =   393216
               AllowUpdate     =   0   'False
               Appearance      =   0
               HeadLines       =   1
               RowHeight       =   16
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
            Begin VB.Label Label15 
               Caption         =   "TglPelayanan :"
               Height          =   255
               Left            =   3600
               TabIndex        =   82
               Top             =   360
               Width           =   1215
            End
            Begin VB.Label Label5 
               Caption         =   "JenisPelayanan :"
               Height          =   255
               Left            =   240
               TabIndex        =   81
               Top             =   360
               Width           =   1335
            End
            Begin VB.Label lblTglPelayanan 
               Caption         =   "TglPelayanan"
               Height          =   255
               Left            =   4920
               TabIndex        =   80
               Top             =   360
               Width           =   1935
            End
            Begin VB.Label lblNamaPelayanan 
               Caption         =   "NamaPelayanan"
               Height          =   255
               Left            =   1680
               TabIndex        =   79
               Top             =   360
               Width           =   1935
            End
         End
         Begin VB.Frame fraHasil 
            Caption         =   "Hasil LIS"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4575
            Left            =   -74880
            TabIndex        =   214
            Top             =   840
            Width           =   18255
            Begin VB.CommandButton cmdCari 
               Caption         =   "Tampilkan Hasil Pemeriksaan"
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
               TabIndex        =   218
               Top             =   4080
               Width           =   2775
            End
            Begin MSFlexGridLib.MSFlexGrid fgDaftarPasien 
               Height          =   4215
               Left            =   3000
               TabIndex        =   215
               Top             =   240
               Width           =   15135
               _ExtentX        =   26696
               _ExtentY        =   7435
               _Version        =   393216
               FixedCols       =   0
               AllowUserResizing=   1
               Appearance      =   0
            End
            Begin MSFlexGridLib.MSFlexGrid fgRiwayatPasien 
               Height          =   3735
               Left            =   120
               TabIndex        =   217
               Top             =   240
               Width           =   2775
               _ExtentX        =   4895
               _ExtentY        =   6588
               _Version        =   393216
               FixedCols       =   0
               FocusRect       =   0
               HighLight       =   2
               SelectionMode   =   1
               Appearance      =   0
            End
         End
         Begin VB.Frame fraketerangan 
            Height          =   1935
            Left            =   -70320
            TabIndex        =   208
            Top             =   1200
            Visible         =   0   'False
            Width           =   4575
            Begin VB.TextBox txtketerangan 
               Appearance      =   0  'Flat
               Height          =   855
               Left            =   240
               MaxLength       =   200
               TabIndex        =   211
               Top             =   480
               Width           =   4095
            End
            Begin VB.CommandButton Command2 
               Caption         =   "Simpan"
               Height          =   375
               Left            =   3240
               TabIndex        =   210
               Top             =   1440
               Width           =   1095
            End
            Begin VB.CommandButton Command3 
               Caption         =   "Batal"
               Height          =   375
               Left            =   2040
               TabIndex        =   209
               Top             =   1440
               Width           =   1095
            End
            Begin VB.Label Label40 
               Caption         =   "Keterangan Batal Pelayanan"
               Height          =   255
               Left            =   240
               TabIndex        =   212
               Top             =   240
               Width           =   2055
            End
         End
         Begin MSDataListLib.DataCombo dcJenisTindakan 
            Height          =   390
            Left            =   -61800
            TabIndex        =   201
            Top             =   4920
            Width           =   4935
            _ExtentX        =   8705
            _ExtentY        =   688
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.CommandButton cmdUbahDataPelayanan 
            Caption         =   "&Ubah Data"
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
            Left            =   -61800
            TabIndex        =   200
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdCetakResumeNew 
            Caption         =   "Cetak &Resume"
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
            Left            =   15120
            TabIndex        =   195
            Top             =   4080
            Width           =   1575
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
            Height          =   375
            Left            =   -61800
            TabIndex        =   194
            Top             =   5040
            Width           =   1695
         End
         Begin VB.CommandButton cmdHasilRad 
            Caption         =   "Hasil Radiologi"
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
            Left            =   13440
            TabIndex        =   193
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton Command1 
            Caption         =   "Lihat Hasil"
            Height          =   375
            Left            =   -74880
            TabIndex        =   192
            Top             =   5040
            Width           =   19695
         End
         Begin VB.Frame cmdPreview 
            Height          =   4575
            Left            =   -74880
            TabIndex        =   172
            Top             =   840
            Width           =   18255
            Begin VB.CommandButton cmdLihatGambar 
               Caption         =   "Lihat Hasil"
               Height          =   375
               Left            =   7800
               TabIndex        =   191
               Top             =   240
               Width           =   1215
            End
            Begin VB.Frame frameDetail 
               Caption         =   "Masukan Intepretasi dan Diagnosis"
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
               Height          =   3735
               Left            =   360
               TabIndex        =   183
               Top             =   600
               Width           =   14175
               Begin VB.CommandButton cmdSimpanIntpretasi 
                  Caption         =   "Simpan"
                  Height          =   375
                  Left            =   11160
                  TabIndex        =   187
                  Top             =   3240
                  Width           =   1095
               End
               Begin VB.CommandButton btnBatalInteprestasi 
                  Caption         =   "Batal"
                  Height          =   375
                  Left            =   12480
                  TabIndex        =   186
                  Top             =   3240
                  Width           =   1095
               End
               Begin VB.TextBox txtDiagnosis 
                  Appearance      =   0  'Flat
                  Height          =   1005
                  IMEMode         =   3  'DISABLE
                  Left            =   120
                  TabIndex        =   185
                  Top             =   2160
                  Width           =   13815
               End
               Begin VB.TextBox txtInterpretasi 
                  Appearance      =   0  'Flat
                  Height          =   1365
                  Left            =   120
                  TabIndex        =   184
                  Top             =   480
                  Width           =   13815
               End
               Begin VB.Label Label38 
                  Caption         =   "Diagnosis"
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
                  Left            =   120
                  TabIndex        =   189
                  Top             =   1920
                  Width           =   1215
               End
               Begin VB.Label Label37 
                  Caption         =   "Intepretasi"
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
                  Left            =   120
                  TabIndex        =   188
                  Top             =   240
                  Width           =   1455
               End
            End
            Begin VB.ComboBox ComboEcg 
               Height          =   315
               Left            =   360
               TabIndex        =   182
               Text            =   "Combo1"
               Top             =   240
               Width           =   5895
            End
            Begin MSDataGridLib.DataGrid dgECG 
               Height          =   1455
               Left            =   360
               TabIndex        =   180
               Top             =   600
               Visible         =   0   'False
               Width           =   13695
               _ExtentX        =   24156
               _ExtentY        =   2566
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
            Begin VB.TextBox Text3 
               Height          =   375
               Left            =   13320
               TabIndex        =   179
               Top             =   240
               Visible         =   0   'False
               Width           =   1215
            End
            Begin VB.TextBox Text2 
               Height          =   375
               Left            =   13320
               TabIndex        =   178
               Top             =   240
               Visible         =   0   'False
               Width           =   1215
            End
            Begin VB.TextBox Text1 
               Height          =   375
               Left            =   13320
               TabIndex        =   177
               Top             =   240
               Visible         =   0   'False
               Width           =   1215
            End
            Begin VB.Frame Frame4 
               Height          =   2295
               Left            =   360
               TabIndex        =   174
               Top             =   960
               Visible         =   0   'False
               Width           =   13695
               Begin VB.PictureBox PictureECG 
                  Height          =   1935
                  Left            =   10440
                  ScaleHeight     =   125
                  ScaleMode       =   3  'Pixel
                  ScaleWidth      =   1863
                  TabIndex        =   176
                  Top             =   0
                  Visible         =   0   'False
                  Width           =   28000
               End
               Begin VB.HScrollBar HScroll1 
                  Height          =   255
                  Left            =   0
                  TabIndex        =   175
                  Top             =   2040
                  Visible         =   0   'False
                  Width           =   13695
               End
            End
            Begin VB.CommandButton cmdAssign 
               Caption         =   "Input Detail"
               Height          =   375
               Left            =   6480
               TabIndex        =   173
               Top             =   240
               Width           =   1215
            End
            Begin MSDataListLib.DataCombo dcAlatecg 
               Height          =   330
               Left            =   360
               TabIndex        =   181
               Top             =   240
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   582
               _Version        =   393216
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
         End
         Begin VB.Frame frmUsPassRiwayatHasilPenunjang 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   120
            TabIndex        =   165
            Top             =   4080
            Width           =   5655
            Begin VB.TextBox txtUserRiwayatHasilPenunjang 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   169
               Top             =   360
               Width           =   1695
            End
            Begin VB.TextBox txtPassRiwayatHasilPenunjang 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   168
               Top             =   720
               Width           =   1695
            End
            Begin VB.CommandButton cmdTutupRiwayatHasilPenunjang 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   167
               Top             =   720
               Width           =   1095
            End
            Begin VB.CommandButton cmdLanjutkanRiwayatHasilPenunjang 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   166
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label36 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   171
               Top             =   360
               Width           =   1455
            End
            Begin VB.Label Label35 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   170
               Top             =   720
               Width           =   1215
            End
         End
         Begin VB.Frame frmUsPassRiwayatPemeriksaan 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   158
            Top             =   4080
            Width           =   5655
            Begin VB.CommandButton cmdLanjutkanRiwayatPemeriksaan 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   162
               Top             =   240
               Width           =   1095
            End
            Begin VB.CommandButton cmdTutupRiwayatPemeriksaan 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   161
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox txtPassRiwayatPemeriksaan 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   160
               Top             =   720
               Width           =   1695
            End
            Begin VB.TextBox txtUserRiwayatPemeriksaan 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   159
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label Label34 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   164
               Top             =   720
               Width           =   1215
            End
            Begin VB.Label Label33 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   163
               Top             =   360
               Width           =   1455
            End
         End
         Begin VB.Frame frmUsPassRiwayatKecelakaan 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   151
            Top             =   4080
            Width           =   5655
            Begin VB.TextBox txtUserRiwayatKecelakaan 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   155
               Top             =   360
               Width           =   1695
            End
            Begin VB.TextBox txtPassRiwayatKecelakaan 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   154
               Top             =   720
               Width           =   1695
            End
            Begin VB.CommandButton cmdTutupRiwayatKecelakaan 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   153
               Top             =   720
               Width           =   1095
            End
            Begin VB.CommandButton cmdLanjutkanRiwayatKecelakaan 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   152
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label32 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   157
               Top             =   360
               Width           =   1455
            End
            Begin VB.Label Label31 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   156
               Top             =   720
               Width           =   1215
            End
         End
         Begin VB.Frame frmUsPassRiwayatKonsul 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   144
            Top             =   4080
            Width           =   5655
            Begin VB.CommandButton cmdLanjutkanRiwayatKonsul 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   148
               Top             =   240
               Width           =   1095
            End
            Begin VB.CommandButton cmdTutupRiwayatKonsul 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   147
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox txtPassRiwayatKonsul 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   146
               Top             =   720
               Width           =   1695
            End
            Begin VB.TextBox txtUserRiwayatKonsul 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   145
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label Label30 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   150
               Top             =   720
               Width           =   1215
            End
            Begin VB.Label Label29 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   149
               Top             =   360
               Width           =   1455
            End
         End
         Begin VB.Frame frmUsPassRiwayatTM 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   137
            Top             =   4080
            Width           =   5655
            Begin VB.TextBox txtUserRiwayatTM 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   141
               Top             =   360
               Width           =   1695
            End
            Begin VB.TextBox txtPassRiwayatTM 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   140
               Top             =   720
               Width           =   1695
            End
            Begin VB.CommandButton cmdTutupRiwayatTM 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   139
               Top             =   720
               Width           =   1095
            End
            Begin VB.CommandButton cmdLanjutkanRiwayatTM 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   138
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label28 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   143
               Top             =   360
               Width           =   1455
            End
            Begin VB.Label Label27 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   142
               Top             =   720
               Width           =   1215
            End
         End
         Begin VB.Frame frmUsPassRiwayatDiagnosa 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   130
            Top             =   4080
            Width           =   5655
            Begin VB.CommandButton cmdLanjutkanRiwayatDiagnosa 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   134
               Top             =   240
               Width           =   1095
            End
            Begin VB.CommandButton cmdTutupRiwayatDiagnosa 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   133
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox txtPassRiwayatDiagnosa 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   132
               Top             =   720
               Width           =   1695
            End
            Begin VB.TextBox txtUserRiwayatDiagnosa 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   131
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label Label26 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   136
               Top             =   720
               Width           =   1215
            End
            Begin VB.Label Label25 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   135
               Top             =   360
               Width           =   1455
            End
         End
         Begin VB.Frame frmUsPassRiwayatCM 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   123
            Top             =   4080
            Width           =   5655
            Begin VB.TextBox txtUserRiwayatCM 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   127
               Top             =   360
               Width           =   1695
            End
            Begin VB.TextBox txtPassCM 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   126
               Top             =   720
               Width           =   1695
            End
            Begin VB.CommandButton cmdTutupRiwayatCM 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   125
               Top             =   720
               Width           =   1095
            End
            Begin VB.CommandButton cmdLanjutkanRiwayatCM 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   124
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label24 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   129
               Top             =   360
               Width           =   1455
            End
            Begin VB.Label Label23 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   128
               Top             =   720
               Width           =   1215
            End
         End
         Begin VB.Frame frmUsPassRiwayatCK 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   116
            Top             =   4080
            Width           =   5655
            Begin VB.CommandButton cmdLanjutkanRiwayatCK 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   120
               Top             =   240
               Width           =   1095
            End
            Begin VB.CommandButton cmdTutupRiwayatCK 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   119
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox txtPassRiwayatCK 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   118
               Top             =   720
               Width           =   1695
            End
            Begin VB.TextBox txtUserRiwayatCK 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   117
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label Label22 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   122
               Top             =   720
               Width           =   1215
            End
            Begin VB.Label Label21 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   121
               Top             =   360
               Width           =   1455
            End
         End
         Begin VB.Frame frmUsPassOA 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   109
            Top             =   4080
            Width           =   5655
            Begin VB.TextBox txtUserPemakaianOA 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   113
               Top             =   360
               Width           =   1695
            End
            Begin VB.TextBox txtPassPelayananOA 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   112
               Top             =   720
               Width           =   1695
            End
            Begin VB.CommandButton txtTutupOA 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   111
               Top             =   720
               Width           =   1095
            End
            Begin VB.CommandButton txtLanjutkanOA 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   110
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label20 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   115
               Top             =   360
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   114
               Top             =   720
               Width           =   1215
            End
         End
         Begin VB.CommandButton cmdReturObat 
            Caption         =   "&Retur"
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
            Left            =   -63240
            TabIndex        =   101
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdUbahCatatanMedis 
            Caption         =   "U&bah Data"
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
            Left            =   -61680
            TabIndex        =   99
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdUbahCatatanKlinis 
            Caption         =   "U&bah Data"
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
            Left            =   -61680
            TabIndex        =   98
            Top             =   4080
            Width           =   1575
         End
         Begin VB.Frame fraOrder 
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
            Left            =   -59400
            TabIndex        =   95
            Top             =   4440
            Visible         =   0   'False
            Width           =   2775
            Begin VB.OptionButton optTindakan 
               Caption         =   "Tindakan"
               Height          =   465
               Left            =   120
               TabIndex        =   97
               Top             =   120
               Width           =   975
            End
            Begin VB.OptionButton optObat 
               Caption         =   "Obat  Alkes"
               Height          =   465
               Left            =   1440
               TabIndex        =   96
               Top             =   120
               Width           =   1215
            End
         End
         Begin VB.Frame fraRiwayatResep 
            Caption         =   "Daftar Riwayat Resep"
            Height          =   3135
            Left            =   -74880
            TabIndex        =   92
            Top             =   840
            Width           =   18375
            Begin VB.CommandButton cmdTutup2 
               Caption         =   "Tutu&p"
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
               Left            =   16200
               TabIndex        =   94
               Top             =   2640
               Width           =   2055
            End
            Begin MSDataGridLib.DataGrid dgRiwayatResepPasien 
               Height          =   2295
               Left            =   120
               TabIndex        =   93
               Top             =   240
               Width           =   18135
               _ExtentX        =   31988
               _ExtentY        =   4048
               _Version        =   393216
               AllowUpdate     =   -1  'True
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
         Begin VB.CommandButton cmdRiwayatResep 
            Caption         =   "&Riwayat Resep"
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
            Left            =   -61560
            TabIndex        =   91
            Top             =   4080
            Width           =   1575
         End
         Begin MSDataGridLib.DataGrid dgAlergi 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   90
            Top             =   840
            Width           =   18375
            _ExtentX        =   32411
            _ExtentY        =   5530
            _Version        =   393216
            AllowUpdate     =   -1  'True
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
         Begin VB.CheckBox chkAlergi 
            Caption         =   "Data Alergi Pasien"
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
            Left            =   -65160
            TabIndex        =   89
            Top             =   4080
            Width           =   1815
         End
         Begin VB.CommandButton cmdCetakResume 
            Caption         =   "Cetak &Resume"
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
            Left            =   16800
            TabIndex        =   88
            Top             =   4080
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.CommandButton cmdTambahTM 
            Caption         =   "&Tambah Data"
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
            Left            =   -58200
            TabIndex        =   87
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdHapusTM 
            Caption         =   "&Hapus Data"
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
            Left            =   -59880
            TabIndex        =   86
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CheckBox chkTampil 
            Caption         =   "Semua Diagnosa"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -67200
            TabIndex        =   85
            Top             =   4080
            Width           =   1815
         End
         Begin VB.CommandButton cmdICD9 
            Caption         =   "&Edit Diagnosa Tindakan [ICD 9]"
            Height          =   375
            Left            =   -63240
            TabIndex        =   84
            Top             =   4080
            Visible         =   0   'False
            Width           =   3255
         End
         Begin VB.CommandButton cmdKehamilandanKB 
            Caption         =   "Data Kehamilan dan KB"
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
            Left            =   -65040
            TabIndex        =   21
            Top             =   4080
            Width           =   3255
         End
         Begin VB.CommandButton cmdUbahOA 
            Caption         =   "&Ubah Data"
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
            Left            =   -61560
            TabIndex        =   73
            Top             =   4080
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.PictureBox picEditQuanttyBarang 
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
            ForeColor       =   &H80000008&
            Height          =   2295
            Left            =   -74880
            ScaleHeight     =   2265
            ScaleWidth      =   7065
            TabIndex        =   61
            Top             =   1680
            Visible         =   0   'False
            Width           =   7095
            Begin VB.Frame fraUbahQuantityBarang 
               Caption         =   "Ubah Quantity Barang"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1935
               Left            =   240
               TabIndex        =   62
               Top             =   120
               Width           =   6615
               Begin VB.TextBox txtNoTerima 
                  Height          =   285
                  Left            =   1440
                  TabIndex        =   100
                  Text            =   "txtNoTerima"
                  Top             =   1680
                  Visible         =   0   'False
                  Width           =   1095
               End
               Begin VB.CommandButton cmdBatalEdit 
                  Caption         =   "Tutu&p"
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
                  Left            =   4800
                  TabIndex        =   69
                  Top             =   1320
                  Width           =   1575
               End
               Begin VB.TextBox txtKdAsalEdit 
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
                  Left            =   1440
                  TabIndex        =   68
                  Text            =   "txtKdAsalEdit"
                  Top             =   1320
                  Visible         =   0   'False
                  Width           =   1095
               End
               Begin VB.TextBox txtJmlBarangEditBaru 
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
                  Height          =   315
                  Left            =   4680
                  TabIndex        =   67
                  Text            =   "0"
                  Top             =   720
                  Width           =   1095
               End
               Begin VB.TextBox txtKdBarangEdit 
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
                  Left            =   240
                  TabIndex        =   66
                  Text            =   "txtKdBarangEdit"
                  Top             =   1320
                  Visible         =   0   'False
                  Width           =   1095
               End
               Begin VB.TextBox txtJmlBarangEditAwal 
                  Alignment       =   1  'Right Justify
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
                  Left            =   1560
                  TabIndex        =   65
                  TabStop         =   0   'False
                  Text            =   "0"
                  Top             =   720
                  Width           =   1095
               End
               Begin VB.TextBox txtNamaBarangEdit 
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
                  Left            =   1560
                  TabIndex        =   64
                  Top             =   360
                  Width           =   4815
               End
               Begin VB.CommandButton cmdSimpanEditBarang 
                  Caption         =   "&Simpan"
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
                  Left            =   3120
                  Style           =   1  'Graphical
                  TabIndex        =   63
                  Top             =   1320
                  Width           =   1575
               End
               Begin VB.Label lbl 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Jumlah Tambahan"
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
                  Left            =   3000
                  TabIndex        =   72
                  Top             =   720
                  Width           =   1470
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
                  Index           =   32
                  Left            =   240
                  TabIndex        =   71
                  Top             =   360
                  Width           =   1065
               End
               Begin VB.Label lbl 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Jumlah Awal"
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
                  Index           =   31
                  Left            =   240
                  TabIndex        =   70
                  Top             =   720
                  Width           =   1005
               End
               Begin VB.Line Line1 
                  X1              =   240
                  X2              =   6360
                  Y1              =   1200
                  Y2              =   1200
               End
            End
         End
         Begin VB.CommandButton cmdEditData 
            Caption         =   "&Edit Data"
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
            Left            =   -66840
            TabIndex        =   60
            Top             =   4080
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.CommandButton cmdCetakCatatanMedis 
            Caption         =   "Cetak"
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
            Left            =   -63360
            TabIndex        =   25
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdCetakHasilPemeriksaan 
            Caption         =   "Cetak"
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
            Left            =   16800
            TabIndex        =   58
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdUbahPT 
            Caption         =   "&Ubah Data Komponen Tarif"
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
            Left            =   -65160
            TabIndex        =   13
            Top             =   4080
            Width           =   3255
         End
         Begin VB.TextBox txtTindakanTotal 
            Alignment       =   1  'Right Justify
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
            Height          =   375
            Left            =   -72000
            TabIndex        =   12
            Top             =   5850
            Width           =   2415
         End
         Begin VB.TextBox txtAlkesTotal 
            Alignment       =   1  'Right Justify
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
            Height          =   375
            Left            =   -71640
            TabIndex        =   17
            Top             =   5850
            Width           =   2415
         End
         Begin VB.CommandButton cmdHapusDataPT 
            Caption         =   "&Hapus Data"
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
            Left            =   -60120
            TabIndex        =   14
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdTambahPT 
            Caption         =   "&Tambah Data"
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
            Left            =   -58440
            TabIndex        =   15
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdHapusDataPOA 
            Caption         =   "&Hapus Data"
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
            Left            =   -59880
            TabIndex        =   18
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdTambahPOA 
            Caption         =   "&Tambah Data"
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
            Left            =   -58200
            TabIndex        =   19
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdDelDiagnosa 
            Caption         =   "&Hapus Data"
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
            Left            =   -59880
            TabIndex        =   29
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdTambahDiagnosa 
            Caption         =   "&Tambah Data"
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
            Left            =   -58200
            TabIndex        =   31
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdCetakDiagnosa 
            Caption         =   "&Cetak"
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
            Left            =   -64920
            TabIndex        =   30
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdCetakRP 
            BackColor       =   &H00000023&
            Caption         =   "&Cetak"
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
            Left            =   -58200
            TabIndex        =   39
            Top             =   4080
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.CheckBox chkRP 
            Caption         =   "Tampilkan Semua"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   -74760
            TabIndex        =   38
            Top             =   5730
            Width           =   1815
         End
         Begin VB.CommandButton cmdTambahCatatanKlinis 
            Caption         =   "&Tambah Data"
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
            Left            =   -58320
            TabIndex        =   23
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdHapusCatataKlinis 
            Caption         =   "&Hapus Data"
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
            Left            =   -60000
            TabIndex        =   22
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdTambahCatatanMedis 
            Caption         =   "&Tambah Data"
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
            Left            =   -58320
            TabIndex        =   27
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdHapusCatatanMedis 
            Caption         =   "&Hapus Data"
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
            Left            =   -60000
            TabIndex        =   26
            Top             =   4080
            Width           =   1575
         End
         Begin VB.CommandButton cmdTambahKonsul 
            Caption         =   "&Tambah Data"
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
            Left            =   -58200
            TabIndex        =   35
            Top             =   5040
            Width           =   1575
         End
         Begin VB.CommandButton cmdHapusKonsul 
            Caption         =   "&Hapus Data"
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
            Left            =   -60000
            TabIndex        =   34
            Top             =   5040
            Width           =   1575
         End
         Begin MSDataGridLib.DataGrid dgTindakan 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   11
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgObatAlkes 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   16
            Top             =   840
            Width           =   18375
            _ExtentX        =   32411
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgRiwayatDiagnosa 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   28
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgRiwayatPemeriksaan 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   37
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgCatatanKlinis 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   20
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgCatatanMedis 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   24
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgRiwayatOperasi 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   32
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgKonsul 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   33
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgKecelakaan 
            Height          =   3135
            Left            =   -74880
            TabIndex        =   36
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgHasilPemeriksaan 
            Height          =   3135
            Left            =   120
            TabIndex        =   59
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   5530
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
         Begin MSDataGridLib.DataGrid dgDataEkg 
            Height          =   3975
            Left            =   -74880
            TabIndex        =   190
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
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
               AllowRowSizing  =   0   'False
               BeginProperty Column00 
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin VB.Frame frmUsPassPelayananTindakan 
            Caption         =   "Masukan Username dan Password"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   -74880
            TabIndex        =   102
            Top             =   4080
            Width           =   5655
            Begin VB.CommandButton cmdLanjutkanPelayananTindakan 
               Caption         =   "Lanjutkan"
               Height          =   375
               Left            =   4200
               TabIndex        =   108
               Top             =   240
               Width           =   1095
            End
            Begin VB.CommandButton cmdBatalUsPassPelayananTindakan 
               Caption         =   "Batal"
               Height          =   375
               Left            =   4200
               TabIndex        =   107
               Top             =   720
               Width           =   1095
            End
            Begin VB.TextBox txtPasswordPelayananTindakan 
               Appearance      =   0  'Flat
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   1920
               PasswordChar    =   "*"
               TabIndex        =   106
               Top             =   720
               Width           =   1695
            End
            Begin VB.TextBox txtUsernamePelayananTindakan 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   105
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label Label18 
               Caption         =   "Password"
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
               Left            =   720
               TabIndex        =   104
               Top             =   720
               Width           =   1215
            End
            Begin VB.Label Label17 
               Caption         =   "Username"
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
               Left            =   720
               TabIndex        =   103
               Top             =   360
               Width           =   1455
            End
         End
         Begin MSDataGridLib.DataGrid DataGrid1 
            Height          =   4455
            Left            =   -74880
            TabIndex        =   213
            Top             =   840
            Width           =   18255
            _ExtentX        =   32200
            _ExtentY        =   7858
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
         Begin VB.Label Label41 
            Alignment       =   2  'Center
            Caption         =   "Cetak Struk (F1)"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -75000
            TabIndex        =   219
            Top             =   4800
            Width           =   18375
         End
         Begin VB.Label LblJumData 
            AutoSize        =   -1  'True
            Caption         =   "10 / 100 Data"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   -57840
            TabIndex        =   216
            Top             =   4080
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Label txtjumlahhapus 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   -65160
            TabIndex        =   207
            Top             =   4560
            Width           =   3255
         End
         Begin VB.Label Label39 
            Caption         =   "Jenis Pemeriksaan"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -61800
            TabIndex        =   202
            Top             =   4560
            Width           =   3975
         End
         Begin VB.Label Label16 
            Caption         =   "CTRL+F2  [untuk ubah dokter]"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -64920
            TabIndex        =   83
            Top             =   4920
            Visible         =   0   'False
            Width           =   2895
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Total Biaya Pelayanan Tindakan"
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
            Left            =   -74760
            TabIndex        =   57
            Top             =   5910
            Width           =   2550
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Total Biaya Pemakaian Obat && Alkes"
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
            Left            =   -74760
            TabIndex        =   56
            Top             =   5910
            Width           =   2925
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Total Biaya Pelayanan"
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
         Left            =   120
         TabIndex        =   54
         Top             =   6000
         Width           =   1755
      End
   End
   Begin VB.Frame Frame3 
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
      Height          =   1095
      Left            =   0
      TabIndex        =   42
      Top             =   960
      Width           =   18735
      Begin VB.TextBox txtKls 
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
         Left            =   9720
         TabIndex        =   7
         Top             =   600
         Width           =   1455
      End
      Begin VB.Frame Frame5 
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
         Height          =   580
         Left            =   7200
         TabIndex        =   43
         Top             =   350
         Width           =   2415
         Begin VB.TextBox txtHr 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1680
            MaxLength       =   6
            TabIndex        =   6
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtBln 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   900
            MaxLength       =   6
            TabIndex        =   5
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtThn 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   120
            MaxLength       =   6
            TabIndex        =   4
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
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
            TabIndex        =   46
            Top             =   270
            Width           =   165
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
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
            TabIndex        =   45
            Top             =   277
            Width           =   240
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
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
            TabIndex        =   44
            Top             =   277
            Width           =   285
         End
      End
      Begin VB.TextBox txtNoPendaftaran 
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
         Left            =   120
         MaxLength       =   10
         TabIndex        =   0
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtNoCM 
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
         Left            =   1560
         TabIndex        =   1
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox txtNamaPasien 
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
         Left            =   3240
         TabIndex        =   2
         Top             =   600
         Width           =   2535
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
         Left            =   5880
         TabIndex        =   3
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtJenisPasien 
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
         Left            =   11280
         TabIndex        =   8
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox txtTglDaftar 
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
         Left            =   13440
         TabIndex        =   9
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Kelas Pelayanan"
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
         Left            =   9720
         TabIndex        =   55
         Top             =   360
         Width           =   1275
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "No. Pendaftaran"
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
         Left            =   120
         TabIndex        =   52
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "No. CM"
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
         Left            =   1560
         TabIndex        =   51
         Top             =   360
         Width           =   1095
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nama Pasien"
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
         Left            =   3240
         TabIndex        =   50
         Top             =   360
         Width           =   1020
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Kelamin"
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
         Left            =   5880
         TabIndex        =   49
         Top             =   360
         Width           =   1065
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Pasien"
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
         Left            =   11280
         TabIndex        =   48
         Top             =   360
         Width           =   960
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Pendaftaran"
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
         Left            =   13440
         TabIndex        =   47
         Top             =   360
         Width           =   1365
      End
   End
   Begin VB.Image Image6 
      Height          =   975
      Left            =   0
      Picture         =   "frmTransaksiPasien.frx":0E52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image5 
      Height          =   975
      Left            =   1800
      Picture         =   "frmTransaksiPasien.frx":3813
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18615
   End
   Begin VB.Image Image4 
      Height          =   975
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   13320
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13455
   End
End
Attribute VB_Name = "frmTransaksiPasien"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim isClick As Boolean
Public IsActive As Boolean
Dim subKdKategoryUser As String
'Dim CurrentX As Integer
Dim subKdDokterTemp As String
Dim strFilterDokter As String
Dim bolTampilGrid As Boolean
Dim mblnStatusCetakRD As Boolean
Dim vbMsgboxRslt As VbMsgBoxResult
Dim stab As String
Dim strFilter, strNoLab, strTanggal As String
Dim grid_size As Double
Dim tiny_grid_size As Double
Dim grid_hor_cnt As Double
Dim tiny_grid_hor_cnt As Double
Dim i As Integer

Dim XPos As Long
Dim YPos As Long
Dim boolMatikanEventChange As Boolean
Dim refreshOtomatis As Boolean

'untuk membersihkan flexgrid pada saat klik next, prev, first, last
Private Sub clearflex()
    fgRiwayatPasien.Rows = 2
    fgDaftarPasien.Rows = 1 'ada header
End Sub

'Untuk load riwayat hasil pemeriksaan LIS dengan filter no Lab
Public Sub loadHasilPeriksa()
    On Error GoTo Errload
    strSQL = "SELECT DISTINCT [No Laboratorium], Tanggal FROM V_Hasil_LIS WHERE NoRM = '" & txtNoCM.Text & "' ORDER BY tanggal DESC"
    Set rs = Nothing
    
    Call msubRecFO(rs, strSQL)
    clearflex
    Call setLvGrid
    
    MousePointer = vbDefault
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'untuk set hasil lis yang detail
Public Sub setLvGrid()
    Dim i As Integer
    On Error GoTo hell
    
    With fgRiwayatPasien
        .RowHeight(0) = 500
        
        .TextMatrix(0, 0) = "No Lab"
        .TextMatrix(0, 1) = "Tanggal"
        
        .ColWidth(0) = 1000
        .ColWidth(1) = 1490
        
        If (rs.EOF = True) Then Exit Sub
        rs.MoveFirst
        Me.Enabled = False
        
        If rs.RecordCount <> 0 Then
            For i = 0 To rs.RecordCount - 1
                MousePointer = vbHourglass
                .Rows = i + 2
    
                .TextMatrix(i + 1, 0) = IIf(IsNull(rs(0)) = True, "", rs(0))
                .TextMatrix(i + 1, 1) = rs(1)
                rs.MoveNext
            Next i
        End If
        Me.Enabled = True
    End With
    Exit Sub
hell:
    Me.Enabled = True
    Call msubPesanError
End Sub

'Untuk meload riwayat hasil pemeriksaan LIS yang sudah pernah didapat dan lebih detail
Public Sub subLoadRiwayatHasilPemeriksaanLis()
On Error GoTo hell
    strFilter = " [No Laboratorium] = '" & strNoLab & "' AND Tanggal = '" & strTanggal & "'"
    strSQL = "Select NoRM,Tanggal,[Nama Pasien], [No Laboratorium], Pemeriksaan, Hasil, [Hasil Mikrobiologi], Satuan, [Nilai Rujukan], FLAG from V_Hasil_LIS where " & strFilter & " ORDER BY [No Laboratorium] desc,DISP_SEQ"
    Set rsabc = Nothing
    Call msubRecFO(rsabc, strSQL)
    Call subSetDetailGrid
    
    MousePointer = vbDefault
    Exit Sub
hell:
    Call msubPesanError
End Sub

Public Sub subSetDetailGrid()
    On Error GoTo hell
    With fgDaftarPasien
       ' .Clear
       If (refreshOtomatis = True) Then
       Else
           .Rows = 1
       End If
        
        .Cols = 10
        
'        .MergeCells = flexMergeFree
        
        .RowHeight(0) = 500
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Tanggal"
        .TextMatrix(0, 2) = "Nama Pasien"
        .TextMatrix(0, 3) = "No Laboratorium"
        .TextMatrix(0, 4) = "Pemeriksaan"
        .TextMatrix(0, 5) = "Hasil"
        .TextMatrix(0, 6) = "Hasil Mikrobiologi"
        .TextMatrix(0, 7) = "Satuan"
        .TextMatrix(0, 8) = "Nilai Rujukan"
        .TextMatrix(0, 9) = "FLAG"
            
        .ColWidth(0) = 0
        .ColWidth(1) = 2000
        .ColWidth(2) = 3000
        .ColWidth(3) = 1600
        .ColWidth(4) = 2500
        .ColWidth(5) = 1500
        .ColWidth(6) = 1500
        .ColWidth(7) = 1500
        .ColWidth(8) = 2000
        .ColWidth(9) = 800
                
        If (rsabc.EOF = True) Or (rsabc.RecordCount = 0) Then Exit Sub
        rsabc.MoveFirst
        Me.Enabled = False
        For i = 0 To rsabc.RecordCount - 1
            MousePointer = vbHourglass
            .Rows = i + 2

            .TextMatrix(i + 1, 0) = IIf(IsNull(rsabc(0)) = True, "", rsabc(0))
            .TextMatrix(i + 1, 1) = rsabc(1)
            .TextMatrix(i + 1, 2) = IIf(IsNull(rsabc(2)) = True, "", rsabc(2))
            .TextMatrix(i + 1, 3) = IIf(IsNull(rsabc(3)) = True, "", rsabc(3))
            .TextMatrix(i + 1, 4) = IIf(IsNull(rsabc(4)) = True, "", rsabc(4))
            .TextMatrix(i + 1, 5) = IIf(IsNull(rsabc(5)) = True, "", rsabc(5))
            .TextMatrix(i + 1, 6) = IIf(IsNull(rsabc(6)) = True, "", rsabc(6))
            .TextMatrix(i + 1, 7) = IIf(IsNull(rsabc(7)) = True, "", rsabc(7))
            .TextMatrix(i + 1, 8) = IIf(IsNull(rsabc(8)) = True, "", rsabc(8))
            .TextMatrix(i + 1, 9) = IIf(IsNull(rsabc(9)) = True, "", rsabc(9))
'            .TextMatrix(i + 1, 10) = IIf(IsNull(rsabc(10)) = True, "", rsabc(10))
            
            DoEvents
            
                strSQLx = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "'"
                Call msubRecFO(rsCek, strSQLx)
                If rsCek.EOF = False Then
                    .Row = i + 1
                    .Col = 5
            
                    strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag in ('H','L')"
                    Call msubRecFO(rs1, strSQL10)
                    If rs1.RecordCount <> 0 Then .CellBackColor = vbYellow
        
                    strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag in ('HH','LL')"
                    Call msubRecFO(rs1, strSQL10)
                    If rs1.RecordCount <> 0 Then .CellBackColor = vbRed
                    
                    strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag = '*' "
                    Call msubRecFO(rs1, strSQL10)
                    If rs1.RecordCount <> 0 Then .CellBackColor = vbYellow
                    
'                    strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag = 'N' "
'                    Call msubRecFO(rs1, strSQL10)
'                    If rs1.RecordCount <> 0 Then .CellBackColor = vbBlue
'                    End If
                End If
            rsabc.MoveNext
    DoEvents
    Next i
    Me.Enabled = True
    End With
Exit Sub
hell:
    Me.Enabled = True
    Call msubPesanError
'    Resume 0
End Sub

Private Sub chkAlergi_Click()
  If chkAlergi.Value = 1 Then
    cmdEditData.Enabled = False
    cmdUbahOA.Enabled = False
    cmdHapusDataPOA.Enabled = False
    cmdTambahPOA.Enabled = False
    cmdRiwayatResep.Enabled = False
    dgAlergi.Visible = True
    
    dgAlergi.Top = 840
    dgAlergi.Left = 120
    
    Call subLoadDataRiwayatAlergiPasien
  
    
   'frmDataAlergiPasien.Show
  Else
    cmdEditData.Enabled = True
    cmdUbahOA.Enabled = True
    cmdHapusDataPOA.Enabled = True
    cmdTambahPOA.Enabled = True
    cmdRiwayatResep.Enabled = True

   ' Unload frmDataAlergiPasien
    dgAlergi.Visible = False
    
  End If

End Sub

Private Sub chkTampil_Click()
    If chkTampil.Value = 1 Then
        Call subLoadRiwayatDiagnosa(True)
    ElseIf chkTampil.Value = 0 Then
        Call subLoadRiwayatDiagnosa(False)
    End If
End Sub

Private Sub chkBelumBayar_Click()

    If Me.chkBelumBayar Then
        optBelumBayar.Enabled = True
        optSudahBayar.Enabled = True
        optBelumBayar.Value = True
        subLoadPelayananDidapat True
        Call subPemakaianObatAlkes

    Else
        subLoadPelayananDidapat False
        Call subPemakaianObatAlkes
        optBelumBayar.Enabled = False
        optSudahBayar.Enabled = False
    End If
    
End Sub

Private Sub chkRP_Click()
    If chkRP.Value = 0 Then
        subLoadRiwayatPemeriksaan False
    Else
        subLoadRiwayatPemeriksaan True
    End If
End Sub

Private Sub Redrawgambar(ByVal x As Integer)
Dim i As Integer
DrawWidth = 10
grid_size = 75
tiny_grid_size = 100
grid_hor_cnt = PictureECG.Width
tiny_grid_hor_cnt = PictureECG.Width
Call PictureECG.Cls
Dim str As String
str = "4,20,44,71,94,105,109,112,113,114,115,116,119,120"
 Dim arr() As String
 arr = Split(str, ",")

For i = 0 To PictureECG.Height
'PictureECG.Line (0, i * tiny_grid_size)-(PictureECG.Width, i * tiny_grid_size), RGB(255, 100, 100)
Next i

For i = 0 To PictureECG.Height
''PictureECG.Line (0, i * tiny_grid_size)-(PictureECG.Width, i * tiny_grid_size), RGB(255, 100, 100)
Next i

For i = 0 To tiny_grid_hor_cnt
If (i = x) Then
'    PictureECG.Line (i * tiny_grid_size, 100)-(i * tiny_grid_size, PictureECG.Height), RGB(255, 100, 100)
    'PictureECG.Line
End If
Next i

For i = 0 To 10
    'PictureECG.Line (i * tiny_grid_size, 0)-(i * tiny_grid_size, PictureECG.Height), RGB(255, 255, 255)
Next i
For i = 0 To PictureECG.Height
    PictureECG.Line (0, i * grid_size)-(PictureECG.Width, i * grid_size), RGB(255, 30, 50)
Next i
If (isClick = True) Then
    PictureECG.Line (x + CurrentX, 200)-(x + CurrentX + 200, 400), RGB(255, 30, 50)
    PictureECG.Line (x + CurrentX + 200, 400)-(x + CurrentX + 400, 400), RGB(255, 30, 50)
    PictureECG.Line (x + CurrentX + 400, 400)-(x + CurrentX + 600, 600), RGB(255, 30, 50)
End If
For i = 0 To UBound(arr)
    If (i <> 0) Then
        PictureECG.Line ((i * grid_size), arr(0) * grid_size)-((i * grid_size), arr(i) * grid_size), RGB(0, 0, 0)
    Else
        PictureECG.Line ((i * grid_size), arr(i) * grid_size)-((i * grid_size), arr(i + 1) * grid_size), RGB(0, 255, 50)
    End If
    
Next i
For i = 0 To grid_hor_cnt
PictureECG.Line ((i * grid_size), 0)-((i * grid_size), PictureECG.Height), RGB(255, 30, 50)
Next i
End Sub

Private Sub cmdAssign_Click()
    Dim arr() As String
    arr = Split(ComboEcg.Text, ":")
    
    frameDetail.Enabled = True
   
    
'Call Redrawgambar(10)
'Dim i As Integer
'DrawWidth = 5
'grid_size = 175 / 8
'tiny_grid_size = 175 / 8 / 5
'grid_hor_cnt = 4000 / grid_size
'tiny_grid_hor_cnt = 4000 / tiny_grid_size
'SetPicSize
'    For i = 0 To 40
'        PictureECG.Line (0, i * tiny_grid_size)-(4000, i * tiny_grid_size), RGB(255, 100, 100)
'    Next i''

    'For i = 0 To tiny_grid_hor_cnt
    '    PictureECG.Line (i * tiny_grid_size, 0)-(i * tiny_grid_size, 175), RGB(255, 100, 100)
    'Next i

    'For i = 0 To 7
    '    PictureECG.Line (0, i * grid_size)-(4000, i * grid_size), RGB(255, 30, 50)
    'Next i

   ' For i = 0 To grid_hor_cnt
    '    PictureECG.Line (i * grid_size, 0)-(i * grid_size, 175), RGB(255, 30, 50)
   ' Next i
    
'    HScroll1.Min = PictureECG.Left
    'HScroll1.Max = PictureECG.Width
    

End Sub

Sub SetPicSize()
    
    HScroll1.Max = PictureECG.ScaleWidth
    HScroll1.LargeChange = Int(HScroll1.Max \ 25) + 1
    HScroll1.SmallChange = Int(HScroll1.Max \ 200) + 1
End Sub

Private Sub cmdCari_Click()
    Call subLoadRiwayatHasilPemeriksaanLis
End Sub

Private Sub cmdCetak_Click()
On Error GoTo Errload
    
    strSQL = "SELECT NoPendaftaran, IdDokterPemeriksa, NamaLengkap AS NamaDokter, KdRuangan " & _
             "FROM PasienRujukanPemeriksa INNER JOIN DataPegawai ON PasienRujukanPemeriksa.IdDokterPemeriksa = DataPegawai.IdPegawai " & _
             "WHERE (NoPendaftaran = '" & dgKonsul.Columns("NoPendaftaran") & "') And (kdRuangan = '" & dgKonsul.Columns("KdRuanganTujuan") & "') "
    Call msubRecFO(rs, strSQL)
    
    mstrNamaDokterPemeriksaTujuan = rs("NamaDokter").Value
    
    strSQL = "SELECT distinct * " & _
    " FROM V_RiwayatRujukanPasien_2 " & _
    " where (NoPendaftaran = '" & dgKonsul.Columns("NoPendaftaran") & "')And (NoOrder = '" & dgKonsul.Columns("NoOrder") & "') "
    Call msubRecFO(rs, strSQL)
    
    If Not rs.EOF Then
        
        mstrNama = dgKonsul.Columns("Dokter Perujuk")

        mstrNoOrder = dgKonsul.Columns("Noorder")
        mstrKdRuanganORS = dgKonsul.Columns("KdRuanganTujuan")
        mstrRuanganTujuan = dgKonsul.Columns("Ruangan Tujuan")
        mdTglAwal = dgKonsul.Columns("TglDirujuk").Value
        mdTglAkhir = dgKonsul.Columns("TglDirujuk").Value
        strCetak = "1"
        mstrNoOrder = dgKonsul.Columns("NoOrder")
        
        strSQL = "Select * from Ruangan where kdruangan='" & rs("kdRuanganTujuan").Value & "' and kdinstalasi='07'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then strCetak2 = "TM" Else strCetak2 = "OA"
        frm_cetak_RincianBiayaKonsul.Show
        Exit Sub
    End If

''With frmKonsul_OrderPelayanan
''    If cmdSimpan.Enabled = True Then Exit Sub
''    mdTglAwal = dtpTglOrderTM.Value
''    mdTglAkhir = dtpTglOrderTM.Value
''    mstrKdRuanganORS = dcRuangan.BoundText
''    If strCito = "Y" Or strCito = "1" Then
''        strNStsCITO = "Ya"
''    ElseIf strCito = "T" Or strCito = "0" Then
''        strNStsCITO = "Tidak"
''    End If
''    strNamaRuangan = dcRuangan.Text
''    mstrNama = dcDokterPerujuk.Text
''    mstrNoOrder = txtNoOrder1.Text
''    If optVerifikasi.Value = True Then
''        strCetak = "0"
''    Else
''        strCetak = "1"
''        strBayarlangsungKonsul = "Y"
''    End If
''    strCetak = "0"
'    strCetak2 = "TM"
'    frm_cetak_RincianBiayaKonsul.Show
'Exit Sub
'End With
Errload:
    Call msubPesanError
End Sub

Private Sub cmdCetakResumeNew_Click()
On Error GoTo pesan
    
   frmCetakResumeMedisNew.Show
    
Exit Sub
pesan:
End Sub

Private Sub cmdDown_Click()
On Error Resume Next
        frmDaftarPasienRJ.dgDaftarPasienRJ.Row = strNavigasi '+ 1
        Call frmDaftarPasienRJ.cmdTP_Click
        Call Riwayat
Exit Sub
End Sub
Private Sub Riwayat()
        Call subPemakaianObatAlkes
        Call subLoadPelayananDidapat
        Call subLoadRiwayatCatatanKlinis
        Call subLoadRiwayatCatatanMedis
        Call subLoadRiwayatDiagnosa(True)
        Call subLoadRiwayatOperasi
        Call subLoadRiwayatKonsul
        Call subLoadRiwayatKecelakaan
        Call subLoadRiwayatPemeriksaan(True)
        Call loadHasilPeriksa
End Sub

Private Sub cmdHasilLabPA_Click()
On Error GoTo hell
    If Left(dgHasilPemeriksaan.Columns("NoLab_Rad").Value, 2) <> "PA" Then Exit Sub
    strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad").Value & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
    Call msubRecFO(rs, strSQL)
    If IsNull(rs(0)) Then
        MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": cmdCetak.Enabled = False: Exit Sub
    End If

    mstrNoHasilLab = dgHasilPemeriksaan.Columns("NoLab_Rad").Value
    vLaporan = ""
    If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
    frmCetakHasilLabPANew.cetakLangsung
    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdHasilRad_Click()
On Error GoTo hell

If dgHasilPemeriksaan.ApproxCount = 0 Then Exit Sub
strSQL = "select value from settingglobal where prefix='ViewHasilInPacs'"
    Call msubRecFO(rs, strSQL)
    If (rs.EOF = False) Then
        If (rs(0).Value = "Y") Then
                Dim openCmd   As Long
                strSQL = "select value from settingglobal where prefix='PathSdkPacs'"
                Call msubRecFO(rs, strSQL)
                If (rs.EOF = False) Then
                    If (Dir(rs(0)) <> "") Then openCmd = Shell(rs(0) & " " & dgHasilPemeriksaan.Columns(0).Value, vbHide)
                Else
                    MsgBox "SDK Tidak ditemukan", vbExclamation, "Informasi"
                End If
                
            Exit Sub
        End If
    End If
Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdLihatGambar_Click()
Dim Path As String
    Path = "C:\SDK\ECG\ECG.Viewer.exe"
    If (Dir(Path) <> "") Then
        Dim result As Long
        result = Shell(Path & " " & Split(ComboEcg.Text, ":")(0), vbHide)
    Else
        MsgBox "SDK tidak ditemukan"
    End If
End Sub

Private Sub cmdNext_Click()
On Error Resume Next
        frmDaftarPasienRJ.dgDaftarPasienRJ.Row = frmDaftarPasienRJ.dgDaftarPasienRJ.Row + 1
        Call frmDaftarPasienRJ.cmdTP_Click
        Call Riwayat
End Sub

Private Sub cmdPrevious_Click()
On Error Resume Next
    If frmDaftarPasienRJ.dgDaftarPasienRJ.Row > 0 Then
        frmDaftarPasienRJ.dgDaftarPasienRJ.Row = frmDaftarPasienRJ.dgDaftarPasienRJ.Row - 1
        Call frmDaftarPasienRJ.cmdTP_Click
        Call Riwayat
    End If

End Sub

Private Sub cmdSimpanIntpretasi_Click()
    Dim arr() As String
    arr = Split(ComboEcg.Text, ":")
    Call MDIUtama.SendData("DaemonLocal", "Assign" & arr(0) & ":" & txtNoCM.Text)
    MDIUtama.Current = ComboEcg
     strSQL = "select NoCM from ECG_Diagnosis where PathFile like '%" & arr(0) & "%'"
    Call msubRecFO(rs, strSQL)
    If (rs.EOF) Then
        strSQL = "insert into ECG_Diagnosis (NOCM,PathFile,Diagnosis,Interpretasi,TglPelayanan) values ('" & txtNoCM.Text & "','" & txtNoCM.Text & "/" & arr(0) & "' ,'" & txtDiagnosis.Text & "','" & txtInterpretasi.Text & "', '" & Format(Now, "yyyy-MM-dd HH:mm:ss") & "' )"
        Call msubRecFO(rs, strSQL)
        txtInterpretasi.SetFocus
    Else
        MsgBox "Hasil sudah di assign ke pasien dengan No Cm " & rs(0)
    End If
    ComboEcg.Enabled = True
    Call MDIUtama.SendData("DaemonLocal", "Assign" & arr(0) & ":" & txtNoCM.Text)
    MDIUtama.Current = ComboEcg
    MsgBox "Data Berhasil Di simpan"
    txtDiagnosis.Text = ""
    txtInterpretasi.Text = ""
End Sub

Private Sub cmdUbahDataPelayanan_Click()
    On Error GoTo duaTambahDuaSamaDenganLima
    
    Dim strIDPegawai As String
    Dim i As Integer
    
    If dgTindakan.Columns("Status Bayar").Value = "Sudah DiBayar" Then
        MsgBox "Pelayanan yang sudah dibayar tidak dapat dirubah", vbCritical, "Validasi"
        Exit Sub
    ElseIf dgTindakan.Columns("Ruang Pelayanan").Value <> mstrNamaRuangan Then
        MsgBox "Pelayanan yang didapat di ruangan lain tidak dapat dirubah di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
    
    vbMsgboxRslt = MsgBox("Yakin akan mengubah pelayanan '" _
    & dgTindakan.Columns("NamaPelayanan").Value & "'" & vbNewLine _
    & "dengan tanggal pelayanan '" & dgTindakan.Columns("TglPelayanan").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub
    
    frmTindakanUbah.Show
    frmTindakanUbah.boolTekanTombolUbahDataPelayanan = True
    frmTindakanUbah.boolTekanTombolUbahDataPelayanan2 = True
    
    If dgTindakan.Columns("IdDokter") <> "" Then
        frmTindakanUbah.chkDilayaniDokter.Value = 1
        frmTindakanUbah.txtDokter = dgTindakan.Columns("IdDokter")
        frmTindakanUbah.dgDokter_DblClick
    Else
        frmTindakanUbah.chkDilayaniDokter.Value = 0
    End If
    
    If frmTindakanUbah.boolTekanTombolUbahDataPelayanan = True Then
        frmTindakanUbah.txtNamaPelayanan.Text = dgTindakan.Columns("KdPelayananRS")
        frmTindakanUbah.strKdDel = dgTindakan.Columns("KdPelayananRS")
    Else
        frmTindakanUbah.txtNamaPelayanan.Text = dgTindakan.Columns("NamaPelayanan")
    End If
    frmTindakanUbah.dgPelayanan_DblClick
    
    frmTindakanUbah.dtpTglPeriksa.Value = dgTindakan.Columns("TglPelayanan")
    frmTindakanUbah.txtKuantitas.Text = dgTindakan.Columns("Jml")
    
'    If dgTindakan.Columns("Pemeriksa") = "Dokter" Then
'        frmTindakanUbah.optDokter.Value = True
'    Else
'        frmTindakanUbah.optParamedis.Value = True
'    End If
    
    If dgTindakan.Columns("CITO") = "Ya" Then
        frmTindakanUbah.optCito.Item(0).Value = True
    Else
        frmTindakanUbah.optCito.Item(1).Value = True
    End If
    
    
    strSQL5 = "Select IdPegawai From PetugasPemeriksaPasienBP Where NoPendaftaran='" & mstrNoPen & "' And KdRuangan='" & dgTindakan.Columns("KdRuangan") & "'" _
    & " And TglPelayanan='" & Format(dgTindakan.Columns("TglPelayanan"), "yyyy-mm-dd hh:mm:ss") & "' And KdPelayananRS='" & dgTindakan.Columns("KdPelayananRS") & "'"
    Call msubRecFO(rsE, strSQL5)
    
    If rsE.RecordCount > 0 Then
        frmTindakanUbah.chkPerawat.Value = vbChecked
    
        For i = 1 To rsE.RecordCount
            frmTindakanUbah.txtNamaPerawat.Text = rsE("IdPegawai")
            frmTindakanUbah.lvPemeriksa.selectedItem.Checked = True
            
            'Memanggil fungsi untuk mengisi Array yang menampung IdPegawai
            frmTindakanUbah.IsiArrayLvPegawai (rsE("IdPegawai"))
    
            rsE.MoveNext
        Next i
        
        rsE.MovePrevious
        strSQL6 = "Select NamaLengkap From DataPegawai Where IdPegawai='" & rsE("IdPegawai") & "'"
        Call msubRecFO(rsF, strSQL6)
        
        frmTindakanUbah.txtNamaPerawat.Text = rsF("NamaLengkap")
        frmTindakanUbah.lvPemeriksa.Visible = False
        
            
    End If
        
'    frmTindakanUbah.txtNamaPelayanan.Enabled = False
    frmTindakanUbah.boolTekanTombolUbahDataPelayanan = False
   
duaTambahDuaSamaDenganLima:

End Sub

Private Sub cmdUp_Click()
        frmDaftarPasienRJ.dgDaftarPasienRJ.Row = 0
        Call frmDaftarPasienRJ.cmdTP_Click
        Call Riwayat

End Sub

Private Sub Command1_Click()
    Dim Path As String
    Path = "C:\SDK\ECG\ECG.Viewer.exe"
    Dim Temp As String
    Temp = ""
    Dim ArrSelBK() As Integer
    Dim i As Integer ' Counter
    Dim intCount As Integer
    intCount = dgDataEkg.SelBookmarks.Count - 1
    If (intCount <> -1) Then
     ReDim ArrSelBK(intCount) ' Declare array to hold bookmarks.
     For i = 0 To intCount
         ArrSelBK(i) = dgDataEkg.SelBookmarks(i)
    ' Perform operations here. If the operations must be
    ' cancelled, exit the loop and use the array to
    ' rollback the changes.
     Next i
     For i = 0 To UBound(ArrSelBK)
         dgDataEkg.Row = ArrSelBK(i) - 1
         Temp = Temp + Chr(34) + dgDataEkg.Columns("PathFile").Value + Chr(34) + " "
     Next i
     
     Else
        Temp = Temp + Chr(34) + dgDataEkg.Columns("PathFile").Value + Chr(34) + " "
    End If
    If (Dir(Path) <> "") Then
        Dim result As Long
        result = Shell(Path & " " & Temp, vbHide)
    Else
        MsgBox "SDK tidak ditemukan"
    End If
End Sub

Private Sub Command2_Click()
 On Error GoTo errHapusData
    If dgTindakan.Columns("Status Bayar").Value = "Sudah DiBayar" Then
        MsgBox "Pelayanan yang sudah dibayar tidak dapat dihapus", vbCritical, "Validasi"
        Exit Sub
    ElseIf dgTindakan.Columns("Ruang Pelayanan").Value <> mstrNamaRuangan Then
    'di tambahkan tgl 5 desember 2017 untuk memberi akses ruangan MCU bisa menghapus tindakan yang bukan dari MCU
         strSQL = "SELECT Value, Prefix from SettingGlobal where Value = '" & mstrKdRuangan & "' AND Prefix ='KdRuanganHapusTindakanMCU' "
         Call msubRecFO(rs, strSQL)
         If rs.EOF = True Then
            MsgBox "Pelayanan yang didapat di ruangan lain tidak dapat dihapus di ruangan ini", vbCritical, "Validasi"
            Exit Sub
         End If
    End If
    vbMsgboxRslt = MsgBox("Yakin akan menghapus pelayanan '" _
    & dgTindakan.Columns("NamaPelayanan").Value & "'" & vbNewLine _
    & "dengan tanggal pelayanan '" & dgTindakan.Columns("TglPelayanan").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

    sp_DelBiayaPelayanan dbcmd
    
   dbConn.Execute "insert into historybatalpelayanan values ('" & txtNoPendaftaran.Text & "','" & mstrNamaRuangan & "','" & Format(dgTindakan.Columns("TglPelayanan").Value, "yyyy/MM/dd HH:mm:ss") & "','" & dgTindakan.Columns("namapelayanan").Value & "', " & _
                    "'" & dgTindakan.Columns("ruang pelayanan").Value & "','" & dgTindakan.Columns("kelas").Value & "','" & dgTindakan.Columns("jenistarif").Value & "','" & dgTindakan.Columns("jml").Value & "'," & _
                    "'" & dgTindakan.Columns("tarif").Value & "','" & dgTindakan.Columns("biayatotal").Value & "','" & dgTindakan.Columns("dokterpemeriksa").Value & "','" & strNmPegawai & "'," & _
                    "getdate(),'" & strNamaHostLocal & "','" & txtketerangan.Text & "')"
                    
    fraDokterP.Visible = False
    MsgBox "Data berhasil dihapus..", vbInformation, "Informasi"
    Call subLoadPelayananDidapat
    Call subPemakaianObatAlkes
    Call subLoadHapusPelayananDidapat
    txtketerangan.Text = ""
    fraketerangan.Visible = False
    Exit Sub
errHapusData:
    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"

    Call subLoadPelayananDidapat
End Sub

Private Sub Command3_Click()
fraketerangan.Visible = False
txtketerangan.Text = ""
Call subLoadHapusPelayananDidapat
End Sub

Private Sub Command4_Click()

End Sub

Private Sub dcJenisTindakan_Change()
   Set rs = Nothing
    If dcJenisTindakan.Text <> "" Then
        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat FROM V_BiayaPelayananTindakan WHERE " _
        & "NoPendaftaran='" & mstrNoPen & "' AND JenisPelayanan = '" & dcJenisTindakan.Text & "' ORDER BY TglPelayanan desc"
    Else
        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat FROM V_BiayaPelayananTindakan WHERE " _
        & "NoPendaftaran='" & mstrNoPen & "' ORDER BY TglPelayanan desc"
    End If
    
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgTindakan.DataSource = rs
    With dgTindakan
        .Columns(0).Width = 1600
        .Columns(1).Width = 2500
        .Columns(2).Width = 3000
        .Columns(3).Width = 1600
        .Columns(4).Width = 900
        .Columns(5).Width = 1000
        .Columns(6).Width = 500
        .Columns(7).Width = 400
        .Columns(7).Alignment = dbgRight
        .Columns(8).Width = 1200
        .Columns(8).Alignment = dbgRight
        .Columns(9).Width = 1200
        .Columns(9).Alignment = dbgRight
        .Columns(10).Width = 2400
        .Columns(11).Width = 1200
        .Columns(12).Width = 0 'KdPelayananRS
        .Columns(13).Width = 0 'KdRuangan
        .Columns(14).Width = 2000
        .Columns(15).Width = 8000

        .Columns(8).NumberFormat = "#,###"
        .Columns(9).NumberFormat = "#,###"
    End With

'    If chkBelumBayar.Value = 0 Then
'        strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPelayananTindakan " _
'        & "WHERE NoPendaftaran='" _
'        & mstrNoPen & "'"
'    Else
        strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPelayananTindakan " _
        & "WHERE NoPendaftaran='" _
        & mstrNoPen & "' AND JenisPelayanan='" & dcJenisTindakan.Text & "'"
'    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount <> 0 Then
        txtTindakanTotal.Text = FormatCurrency(rs.Fields(0).Value, 2)
    Else
        txtTindakanTotal.Text = FormatCurrency(0, 2)
    End If
    If txtAlkesTotal.Text = "" Then
        txtAlkesTotal.Text = 0
        txtAlkesTotal.Text = FormatCurrency(txtAlkesTotal.Text, 2)
    End If
    If FormatCurrency(rs.Fields(0).Value, 2) <> Null Then
        txtGrandTotal.Text = CCur(txtTindakanTotal.Text) + CCur(txtAlkesTotal)
        txtGrandTotal.Text = FormatCurrency(txtGrandTotal.Text, 2)
    Else
        txtGrandTotal.Text = (txtTindakanTotal.Text)
        txtGrandTotal.Text = txtGrandTotal.Text
    End If
    
    Exit Sub
End Sub

Private Sub dcSource()
On Error Resume Next
    Call msubDcSource(dcJenisTindakan, rs, "SELECT Distinct JenisPelayanan,JenisPelayanan FROM V_BiayaPelayananTindakan WHERE NoPendaftaran='" & mstrNoPen & "'")
Exit Sub
End Sub

Private Sub dcJenisTindakan_Click(Area As Integer)
Call dcSource
End Sub

Private Sub dgHasilLis_Click()
    
End Sub

Private Sub dgHasilLis_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdCetakHasilPemeriksaan.SetFocus
End Sub

Private Sub fgDaftarPasien_RowColChange()
    lblJumData.Caption = fgDaftarPasien.Row & " / " & fgDaftarPasien.Rows - 1 & " Data"
End Sub

Private Sub fgRiwayatPasien_Click()
    Dim started, stopped As Integer
    If fgRiwayatPasien.Row > fgRiwayatPasien.RowSel Then
        started = fgRiwayatPasien.RowSel
        stopped = fgRiwayatPasien.Row
    Else
        started = fgRiwayatPasien.Row
        stopped = fgRiwayatPasien.RowSel
    End If

    For i = started To stopped
        strNoLab = fgRiwayatPasien.TextMatrix(i, 0)
        strTanggal = fgRiwayatPasien.TextMatrix(i, 1)
    Next i
    
    fgRiwayatPasien.RowSel = fgRiwayatPasien.Row
End Sub

Private Sub HScroll1_Change()
'    PictureECG.Width = PictureECG.Width + HScroll1.Value
    PictureECG.Left = 0 - HScroll1.Value
    cmdAssign_Click
    
   ' Call cmdAssign_Click
End Sub

Private Sub HScroll1_Scroll()
    PictureECG.Left = 0 - HScroll1.Value
End Sub

Private Sub cmdBatalDokter_Click()
    fraDokterP.Visible = False
    txtDokter.Text = ""
End Sub

Private Sub cmdBatalEdit_Click()
    picEditQuanttyBarang.Visible = False
End Sub

Private Sub cmdBatalUsPassPelayananTindakan_Click()
    txtUsernamePelayananTindakan.Text = ""
    txtPasswordPelayananTindakan.Text = ""
End Sub

Private Sub cmdCetakCatatanMedis_Click()
    On Error GoTo hell
    If dgCatatanMedis.ApproxCount = 0 Then Exit Sub
    cmdCetakCatatanMedis.Enabled = False
    frmCetakCatatanMedis.Show
    cmdCetakCatatanMedis.Enabled = True
    Exit Sub
hell:
    cmdCetakCatatanMedis.Enabled = True
End Sub

Private Sub cmdCetakDiagnosa_Click()
    On Error GoTo hell

    If dgRiwayatDiagnosa.ApproxCount = 0 Then Exit Sub
    Call chkTampil_Click
    
    vLaporan = ""
    If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
    mblnStatusCetakRD = True

    frm_cetak_info_diag_viewer.Show
hell:
End Sub

Private Sub cmdCetakHasilPemeriksaan_Click()
    On Error GoTo Errload
    Dim pesan As VbMsgBoxResult
    If dgHasilPemeriksaan.ApproxCount = 0 Then Exit Sub
    
    pesan = MsgBox("Apakah anda ingin langsung mencetak laporan? " & vbNewLine & "Pilih No jika ingin ditampilkan terlebih dahulu ", vbQuestion + vbYesNo, "Konfirmasi")
    vLaporan = ""
    If pesan = vbYes Then vLaporan = "Print" Else vLaporan = "view"
    

    cmdCetakHasilPemeriksaan.Enabled = False
    strSQL = "SELECT * FROM V_RiwayatHasilPemeriksaan" & _
    " WHERE NoCM = '" & mstrNoCM & "'"
    Call msubRecFO(rs, strSQL)
    If rs.RecordCount = 0 Then
        cmdCetakHasilPemeriksaan.Enabled = True
        Exit Sub
    End If

    mstrNoLabRad = dgHasilPemeriksaan.Columns("NoLab_Rad").Value

    Select Case dgHasilPemeriksaan.Columns("KdInstalasi").Value
        Case "09" 'lab pk
                strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad") & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
                Call msubRecFO(rs, strSQL)
                If IsNull(rs(0)) Then
                    MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": GoTo lanjut
                End If

            Set frmcetakhasillab = Nothing
            frmcetakhasillab.cetakLangsung

        Case "16" 'lab pa
            strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad") & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
            Call msubRecFO(rs, strSQL)
            If IsNull(rs(0)) Then
                MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": GoTo lanjut
            End If
       
            Set frmCetakHasilLabPANew = Nothing
            frmCetakHasilLabPANew.cetakLangsung

        Case "10" 'radiologi
            strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad") & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
            Call msubRecFO(rs, strSQL)
            If IsNull(rs(0)) Then
                MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": GoTo lanjut
            End If
            Set frmCetakHasilRadiologi = Nothing
            frmCetakHasilRadiologi.cetakLangsung

        Case Else
            Call subLoadDiagramOdonto
    End Select
lanjut:
    cmdCetakHasilPemeriksaan.Enabled = True

    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub cmdCetakResume_Click()
    vLaporan = ""
    If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
'
'
''-------- add Dayz
'    If dgHasilPemeriksaan.Row < 0 Then
'        MsgBox "Data Tidak Ada", vbInformation
'    Else
'    Select Case dgHasilPemeriksaan.Columns("KdInstalasi").Value
'        Case "09" 'lab pk
'                strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad") & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
'                Call msubRecFO(rs, strSQL)
'                If IsNull(rs(0)) Then
'                    MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": Exit Sub
'                End If
'
'            Set frmCetakDataRiwayatPemeriksaanPasien = Nothing
'            frmCetakDataRiwayatPemeriksaanPasien.cetakLangsung
'
'        Case "16" 'lab pa
'            strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad") & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
'            Call msubRecFO(rs, strSQL)
'            If IsNull(rs(0)) Then
'                MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": Exit Sub
'            End If
'
'            Set frmCetakDataRiwayatPemeriksaanPasien = Nothing
'            frmCetakDataRiwayatPemeriksaanPasien.cetakLangsung
'
'        Case "10" 'radiologi
'            strSQL = "select NoVerifikasi from HasilPemeriksaan where NoLab_Rad='" & dgHasilPemeriksaan.Columns("NoLab_Rad") & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
'            Call msubRecFO(rs, strSQL)
'            If IsNull(rs(0)) Then
'                MsgBox "Data hasil belum di verifikasi..", vbCritical, "Validasi": Exit Sub
'            End If
'            Set frmCetakDataRiwayatPemeriksaanPasien = Nothing
            frmCetakDataRiwayatPemeriksaanPasien.Show
'    End Select
'    End If
'-------- End Dayz
End Sub

Private Sub cmdDelDiagnosa_Click()

    Dim vbMsgboxRslt As VbMsgBoxResult
    Dim dbcmd As New ADODB.Command
    On Error GoTo errHapusData
    If dgRiwayatDiagnosa.ApproxCount = 0 Then Exit Sub
    If dgRiwayatDiagnosa.Columns("Ruang Periksa").Value <> mstrNamaRuangan Then
        MsgBox "Diagnosa yang didapat di ruangan lain tidak dapat dihapus di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
    vbMsgboxRslt = MsgBox("Apakah anda yakin akan menghapus diagnosa '" _
    & dgRiwayatDiagnosa.Columns("Diagnosa ICD 10").Value & "'" & vbNewLine _
    & "Dengan tanggal pelayanan '" & dgRiwayatDiagnosa.Columns("TglPeriksa").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

    'diagnosa utama hanya bisa di-replace
    If dgRiwayatDiagnosa.Columns(14).Value <> "05" Then
        sp_DelDiagnosa dbcmd
        subLoadRiwayatDiagnosa (False)
        MsgBox "Penghapusan data berhasil", vbInformation, "Informasi"
    Else
        MsgBox "Diagnosa Utama hanya bisa diganti", vbInformation, "Informasi"
        Exit Sub
    End If

    Exit Sub
errHapusData:

    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"

End Sub

Private Sub cmdHapusCatataKlinis_Click()
    On Error GoTo errHapusData

    Dim vbMsgboxRslt As VbMsgBoxResult
    Dim dbcmd As New ADODB.Command

    If dgCatatanKlinis.ApproxCount = 0 Then Exit Sub

    If dgCatatanKlinis.Columns("Ruang Pemeriksaan").Value <> mstrNamaRuangan Then
        MsgBox "Catatan klinis yang didapat di ruangan lain tidak dapat dihapus di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
    vbMsgboxRslt = MsgBox("Apakah anda yakin akan menghapus catatan klinis pasien '" _
    & dgCatatanKlinis.Columns("NoPendaftaran").Value & "'" & vbNewLine _
    & "Dengan tanggal periksa '" & dgCatatanKlinis.Columns("TglPeriksa").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

    sp_DelBiayaCatatanKlinis dbcmd
    Call subLoadRiwayatCatatanKlinis
    MsgBox "Penghapusan data berhasil", vbInformation, "Informasi"

    Exit Sub
errHapusData:
    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"
End Sub

Private Sub cmdHapusCatatanMedis_Click()
    On Error GoTo errHapusData

    Dim vbMsgboxRslt As VbMsgBoxResult
    Dim dbcmd As New ADODB.Command

    If dgCatatanMedis.ApproxCount = 0 Then Exit Sub

    If dgCatatanMedis.Columns("RuangPemeriksaan").Value <> mstrNamaRuangan Then
        MsgBox "Catatan medis yang didapat di ruangan lain tidak dapat dihapus di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
    vbMsgboxRslt = MsgBox("Apakah anda yakin akan menghapus catatan medis pasien '" _
    & dgCatatanMedis.Columns("NoPendaftaran").Value & "'" & vbNewLine _
    & "Dengan tanggal periksa '" & dgCatatanMedis.Columns("TglPeriksa").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

    sp_DelBiayaCatatanMedis dbcmd
    sp_Alergi dbcmd
    Call subLoadRiwayatCatatanMedis
    MsgBox "Penghapusan data berhasil", vbInformation, "Informasi"

    Exit Sub
errHapusData:
    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"
End Sub

'Store procedure untuk menghapus catatan medis Alergi
Private Sub sp_Alergi(ByVal adoCommand As ADODB.Command)
    On Error GoTo Errload

    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dgCatatanMedis.Columns("TglPeriksa").Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, dgCatatanMedis.Columns("IdDokter").Value)
        .Parameters.Append .CreateParameter("KdAlergi", adChar, adParamInput, 2, IIf(dgCatatanMedis.Columns("kdalergi").Value = "", Null, dgCatatanMedis.Columns("kdalergi").Value))
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 1000, Null)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "D")

        .ActiveConnection = dbConn
        .CommandText = "dbo.AUD_CatatanAlergiPasien"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Catatan Medis Pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("AUD_CatatanAlergiPasien")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub cmdHapusDataPOA_Click()
    Dim adoCommand As New ADODB.Command
    Dim i As Integer
    
    On Error GoTo errHapusData
    If dgObatAlkes.ApproxCount <= 0 Then Exit Sub
    If dgObatAlkes.Columns("Status Bayar").Value = "Sudah DiBayar" Then
        MsgBox "Pemakaian Obat dan Alkes yang sudah dibayar tidak dapat dihapus", vbCritical, "Validasi"
        Exit Sub
    ElseIf dgObatAlkes.Columns("Ruang Pelayanan").Value <> mstrNamaRuangan Then
        MsgBox "Pemakaian Obat dan Alkes yang didapat di ruangan lain tidak dapat dihapus di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    ElseIf dgObatAlkes.Columns("Status Retur").Value = "Retur" Then
        MsgBox "Pemakaian Obat dan Alkes yang Retur Tidak dapat dihapus", vbCritical, "Validasi"
        Exit Sub
    End If
    
    vbMsgboxRslt = MsgBox("Apakah anda yakin akan menghapus pemakaian obat dan alkes '" _
    & dgObatAlkes.Columns("NamaBarang").Value & "'" & vbNewLine _
    & "Dengan tanggal pelayanan '" & dgObatAlkes.Columns("TglPelayanan").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

    If bolStatusFIFO = True Then
        strSQL = "SELECT * FROM V_BiayaPemakaianObatAlkes WHERE NoPendaftaran='" & mstrNoPen & "' and KdBarang='" & dgObatAlkes.Columns("KdBarang") & "' " _
        & "and KdRuangan='" & mstrKdRuangan & "' and KdAsal='" & dgObatAlkes.Columns("KdAsal") & "' and SatuanJml='" & dgObatAlkes.Columns("Sat") & "' " _
        & "and tglPelayanan='" & Format(dgObatAlkes.Columns("TglPelayanan").Value, "yyyy/MM/dd HH:mm:ss") & "' Order by NoTerima Desc"
        Set rs = Nothing
        rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
        If rs.EOF = False Then
            rs.MoveFirst
            For i = 1 To rs.RecordCount
                Set dbcmd = New ADODB.Command
                With dbcmd
                    .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
                    .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, rs("KdBarang"))
                    .Parameters.Append .CreateParameter("KdAsal", adChar, adParamInput, 2, rs("KdAsal"))
                    .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
                    .Parameters.Append .CreateParameter("Satuan", adChar, adParamInput, 1, rs("SatuanJml"))
                    .Parameters.Append .CreateParameter("JmlBrg", adDouble, adParamInput, , rs("JmlBarang"))
                    .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
                    .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(rs("TglPelayanan"), "yyyy/MM/dd HH:mm:ss"))
                    .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
                    .Parameters.Append .CreateParameter("NoTerima", adChar, adParamInput, 10, rs("NoTerima"))
                    .Parameters.Append .CreateParameter("ResepKe", adTinyInt, adParamInput, , rs("ResepKe"))

                    .ActiveConnection = dbConn
                    .CommandText = "dbo.Delete_PemakaianObatAlkes"
                    .CommandType = adCmdStoredProc
                    
'                    dbConn.BeginTrans
                    .Execute
'                    dbConn.RollbackTrans
                    

                    If Not (.Parameters("RETURN_VALUE").Value = 0) Then
                        MsgBox "Ada Kesalahan dalam penghapusan data pemakaian obat dan alkes", vbCritical, "Validasi"
                        Exit Sub
                    End If
                    Call deleteADOCommandParameters(dbcmd)
                    Set dbcmd = Nothing
                End With

                rs.MoveNext
            Next i
            Call Add_HistoryLoginActivity("Delete_PemakaianObatAlkes")
        End If
    Else
        Set dbcmd = New ADODB.Command
        With dbcmd
            .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
            .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, dgObatAlkes.Columns("KdBarang").Value)
            .Parameters.Append .CreateParameter("KdAsal", adChar, adParamInput, 2, dgObatAlkes.Columns("KdAsal").Value)
            .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
            .Parameters.Append .CreateParameter("Satuan", adChar, adParamInput, 1, dgObatAlkes.Columns("Sat").Value)
            .Parameters.Append .CreateParameter("JmlBrg", adDouble, adParamInput, , dgObatAlkes.Columns("Jml").Value)
            .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
            .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(dgObatAlkes.Columns("TglPelayanan").Value, "yyyy/MM/dd HH:mm:ss"))
            .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
            .Parameters.Append .CreateParameter("NoTerima", adChar, adParamInput, 10, dgObatAlkes.Columns("NoTerima").Value)
            .Parameters.Append .CreateParameter("ResepKe", adTinyInt, adParamInput, , dgObatAlkes.Columns("ResepKe"))
            
            .ActiveConnection = dbConn
            .CommandText = "dbo.Delete_PemakaianObatAlkes"
            .CommandType = adCmdStoredProc
            .Execute

            If Not (.Parameters("RETURN_VALUE").Value = 0) Then
                MsgBox "Ada Kesalahan dalam penghapusan data pemakaian obat dan alkes", vbCritical, "Validasi"
                Exit Sub
            Else
                Call Add_HistoryLoginActivity("Delete_PemakaianObatAlkes")
            End If
            Call deleteADOCommandParameters(dbcmd)
            Set dbcmd = Nothing
        End With
    End If
    Call subPemakaianObatAlkes
    MsgBox "Data berhasil dihapus", vbInformation, "Informasi"

    Exit Sub
errHapusData:
    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"
'    Resume 0
End Sub

Private Sub cmdHapusDataPT_Click()
  fraketerangan.Visible = True
  txtketerangan.Text = ""
End Sub

'Store procedure untuk menghapus biaya pelayanan pasien
Private Sub sp_DelBiayaPelayanan(ByVal adoCommand As ADODB.Command)
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        
         strSQL = "SELECT Value, Prefix from SettingGlobal where Value = '" & mstrKdRuangan & "' AND Prefix ='KdRuanganHapusTindakanMCU' "
         Call msubRecFO(rs, strSQL)
         If rs.EOF = True Then
            .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
         Else
            .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dgTindakan.Columns("KdRuangan").Value)
         End If
        ' Ini
'        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, dgTindakan.Columns("KdPelayananRS").Value)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(dgTindakan.Columns("TglPelayanan").Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_BiayaPelayananNew"
        .CommandType = adCmdStoredProc
'        dbConn.BeginTrans
        .Execute
'        dbConn.RollbackTrans

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penghapusan Biaya Pelayanan Pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Delete_BiayaPelayananNew")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Private Sub cmdHapusKonsul_Click()
    On Error GoTo errHapusData

    Dim vbMsgboxRslt As VbMsgBoxResult
    Dim dbcmd As New ADODB.Command
    
    If dgKonsul.ApproxCount = 0 Then Exit Sub
    
    If dgKonsul.Columns("Ruangan Perujuk").Value <> mstrNamaRuangan Then
        MsgBox "Data rujukan yang didapat di ruangan lain tidak dapat dihapus di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
    
    If dgKonsul.Columns("StatusPeriksa").Value = "Sudah" Then
        strSQLRZ = "SELECT * FROM Biayapelayanan WHERE nopendaftaran='" & dgKonsul.Columns("NoPendaftaran").Value & "' AND kdruangan='" & dgKonsul.Columns("KdRuanganTujuan").Value & "'"
        Call msubRecFO(rsRZ, strSQLRZ)
        If rsRZ.EOF = True Then
        vbMsgboxRslt = MsgBox("Pasien tersebut sudah diperiksa. Apakah ingin diubah status belum periksa? " _
        & "'", vbQuestion + vbYesNo, "Konfirmasi")
            If vbMsgboxRslt = vbNo Then
                Exit Sub
            Else
                Call msubRecFO(rsRZ, "Update PasienRujukan Set StatusPeriksa='T' Where Nopendaftaran='" & txtNoPendaftaran.Text & "' and KdRuanganAsal='" & mstrKdRuangan & "'  and StatusPeriksa='Y'")
                Call subLoadRiwayatKonsul
                Exit Sub
            End If
        Else
            MsgBox "Riwayat Konsul tidak dapat di hapus karena sudah ada tindakan", vbCritical, "Validasi"
            Exit Sub
        End If
    End If
    
    vbMsgboxRslt = MsgBox("Apakah anda yakin akan menghapus data rujukan pasien '" _
        & dgKonsul.Columns("NoPendaftaran").Value & "'" & vbNewLine _
        & "Dengan tanggal periksa '" & dgKonsul.Columns("TglDirujuk").Value _
        & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

'---------- Dayz
'Format(dgObatAlkes.Columns("TglPelayanan").Value, "yyyy/MM/dd HH:mm:ss")
'    If dgKonsul.Columns("Keterangan").Value = "Internal" Then
'        StrSQL12 = "SELECT StrukOrder.NoOrder, StrukOrder.TglOrder, StrukOrder.KdRuangan, StrukOrder.KdRuanganTujuan, StrukOrder.KdSupplier, StrukOrder.IdUser," _
'                & " DetailOrderPelayananTM.NoPendaftaran FROM StrukOrder INNER JOIN DetailOrderPelayananTM ON StrukOrder.NoOrder = DetailOrderPelayananTM.NoOrder" _
'                & " WHERE StrukOrder.KdRuangan = '" & dgKonsul.Columns("KdRuanganAsal").Value & "' AND StrukOrder.KdRuanganTujuan = '" & dgKonsul.Columns("KdRuanganTujuan").Value & "' AND StrukOrder.TglOrder = '" & Format(dgKonsul.Columns("TglDirujuk").Value, "yyyy/MM/dd HH:mm:ss") & "'"
'    Else
'        StrSQL12 = "SELECT StrukOrder.NoOrder, StrukOrder.TglOrder, StrukOrder.KdRuangan, StrukOrder.KdRuanganTujuan, StrukOrder.KdSupplier, StrukOrder.IdUser," _
'                & " DetailOrderPelayananTM.NoPendaftaran FROM StrukOrder INNER JOIN DetailOrderPelayananTM ON StrukOrder.NoOrder = DetailOrderPelayananTM.NoOrder" _
'                & " WHERE StrukOrder.KdRuangan = '" & dgKonsul.Columns("KdRuanganAsal").Value & "' AND StrukOrder.TglOrder = '" & Format(dgKonsul.Columns("TglDirujuk").Value, "yyyy/MM/dd HH:mm:ss") & "'"
    If dgKonsul.Columns("Keterangan").Value = "Internal" Then
        StrSQL12 = "SELECT StrukOrder.NoOrder, StrukOrder.TglOrder, StrukOrder.KdRuangan, StrukOrder.KdRuanganTujuan, StrukOrder.KdSupplier, StrukOrder.IdUser," _
                & " DetailOrderPelayananTM.NoPendaftaran FROM StrukOrder LEFT OUTER JOIN DetailOrderPelayananTM ON StrukOrder.NoOrder = DetailOrderPelayananTM.NoOrder" _
                & " WHERE StrukOrder.KdRuangan = '" & dgKonsul.Columns("KdRuanganAsal").Value & "' AND StrukOrder.KdRuanganTujuan = '" & dgKonsul.Columns("KdRuanganTujuan").Value & "' AND StrukOrder.TglOrder = '" & Format(dgKonsul.Columns("TglDirujuk").Value, "yyyy/MM/dd HH:mm:ss") & "'"
    Else
        StrSQL12 = "SELECT StrukOrder.NoOrder, StrukOrder.TglOrder, StrukOrder.KdRuangan, StrukOrder.KdRuanganTujuan, StrukOrder.KdSupplier, StrukOrder.IdUser," _
                & " DetailOrderPelayananTM.NoPendaftaran FROM StrukOrder LEFT OUTER JOIN DetailOrderPelayananTM ON StrukOrder.NoOrder = DetailOrderPelayananTM.NoOrder" _
                & " WHERE StrukOrder.KdRuangan = '" & dgKonsul.Columns("KdRuanganAsal").Value & "' AND StrukOrder.TglOrder = '" & Format(dgKonsul.Columns("TglDirujuk").Value, "yyyy/MM/dd HH:mm:ss") & "'"

    End If

'---------- End Dayz

    Call msubRecFO(rsL, StrSQL12)
    If rsL.EOF = True And dgKonsul.Columns("StatusPeriksa") = "Batal" Then
        MsgBox "Pasien batal periksa tidak bisa dihapus", vbCritical
    Exit Sub
    End If
    
    sp_DelKonsul dbcmd
'    sp_DelBiayaPelayanan dbcmd

    strSQL10 = "Delete DetailOrderPelayananTM where NoPendaftaran='" & txtNoPendaftaran.Text & "' AND NoOrder ='" & rsL(0).Value & "' "
    Call msubRecFO(rs, strSQL10)

    strSQL = "Delete DetailOrderPelayananTM where NoPendaftaran='" & txtNoPendaftaran.Text & "' AND NoOrder ='" & rsL(0).Value & "' "
    Call msubRecFO(rsa1, strSQL)
    
    strSQL = "Delete DetailOrderPelayananOA where NoPendaftaran='" & txtNoPendaftaran.Text & "' AND NoOrder ='" & rsL(0).Value & "' "
    Call msubRecFO(rs2, strSQL)

'    strSQL = "Delete StrukOrder where NoOrder ='" & rsL(0).Value & "' "
'    Call msubRecFO(rsB, strSQL)
    
    Call subLoadRiwayatKonsul
    MsgBox "Data berhasil dihapus ", vbInformation, "Informasi"

Exit Sub
errHapusData:
    Call msubPesanError
    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"
End Sub

Private Sub cmdHapusTM_Click()
    On Error GoTo errHapusData
    If dgRiwayatOperasi.ApproxCount = 0 Then Exit Sub
    vbMsgboxRslt = MsgBox("Apakah anda yakin akan menghapus tindakan medis pasien '" _
    & dgRiwayatOperasi.Columns("NoHasilPeriksa").Value & "'" & vbNewLine _
    & "Dengan tanggal periksa '" & dgRiwayatOperasi.Columns("TglMulaiPeriksa").Value _
    & "'", vbQuestion + vbYesNo, "Konfirmasi")
    If vbMsgboxRslt = vbNo Then Exit Sub

    dbConn.Execute "DELETE FROM DetailHasilTindakanMedisPasien WHERE NoHasilPeriksa = '" & dgRiwayatOperasi.Columns("NoHasilPeriksa") & "' and NoPendaftaran = '" & dgRiwayatOperasi.Columns("NoPendaftaran") & "'"
    dbConn.Execute "DELETE FROM HasilTindakanMedis WHERE NoHasilPeriksa = '" & dgRiwayatOperasi.Columns("NoHasilPeriksa") & "' and NoPendaftaran = '" & dgRiwayatOperasi.Columns("NoPendaftaran") & "'"

    MsgBox "Data berhasil dihapus..", vbInformation, "Informasi"
    Call subLoadRiwayatOperasi
    Exit Sub
errHapusData:
    MsgBox "Data gagal dihapus, hubungi administrator", vbCritical, "Validasi"

End Sub

Private Sub cmdICD9_Click()
    On Error GoTo hell

    If dgRiwayatDiagnosa.ApproxCount = 0 Then Exit Sub
    If dgRiwayatDiagnosa.Columns(0) <> txtNoPendaftaran.Text Then
        MsgBox "No Pendaftaran tidak sama, mohon isi diagnosanya [ICD 10] dahulu", vbExclamation, "Validasi"
        cmdTambahDiagnosa.SetFocus
        Exit Sub
    End If
    Set rs = Nothing
    rs.Open "Select KdJenisDiagnosa From JenisDiagnosa Where KdJenisDiagnosa = '" & dgRiwayatDiagnosa.Columns(14) & "'", dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.EOF = True Then
        MsgBox dgRiwayatDiagnosa.Columns(3) & " tidak terdapat di ruangan " & mstrNamaRuangan, vbExclamation, "Validasi"
        cmdTambahDiagnosa.SetFocus
        Exit Sub
    End If
    Me.Enabled = False
    mstrKdDiagnosa = ""
    mstrKdDiagnosa = dgRiwayatDiagnosa.Columns(4)
    mstrKdJenisDiagnosaTindakan = ""
    mstrKdJenisDiagnosaTindakan = dgRiwayatDiagnosa.Columns(15)
    mstrKdDiagnosa9 = dgRiwayatDiagnosa.Columns(7)
    bolEditDiagnosa = True

    With frmPeriksaDiagnosa
        .Show
        .txtNoPendaftaran = txtNoPendaftaran.Text
        .txtNoCM = txtNoCM.Text
        .txtNamaPasien = txtNamaPasien.Text
        .txtSex = frmTransaksiPasien.txtSex.Text
        .txtThn = txtThn.Text
        .txtBln = txtBln.Text
        .txtHari = txtHr.Text

        strSQL = "SELECT dbo.RegistrasiRI.IdDokter, dbo.DataPegawai.NamaLengkap " & _
        " FROM dbo.RegistrasiRI INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRI.IdDokter = dbo.DataPegawai.IdPegawai " & _
        " WHERE (dbo.RegistrasiRI.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
        Call msubRecFO(rs, strSQL)

        If Not rs.EOF Then
            .txtDokter.Text = rs(1).Value
            mstrKdDokter = rs(0).Value
            intJmlDokter = rs.RecordCount
            .fraDokter.Visible = False
        Else
            .txtDokter.Text = dgRiwayatDiagnosa.Columns(10)
            mstrKdDokter = dgRiwayatDiagnosa.Columns(16)
            intJmlDokter = 1
            .fraDokter.Visible = False
        End If

        .dtpTglPeriksa.Value = dgRiwayatDiagnosa.Columns(2)
        .dcJenisDiagnosa.BoundText = dgRiwayatDiagnosa.Columns(14)
        .dcJenisDiagnosaTindakan.BoundText = dgRiwayatDiagnosa.Columns(15)
        
        .txtKodeICD = mstrKdDiagnosa
        .txtKodeICD9 = mstrKdDiagnosa9
        
        .dcJenisDiagnosa.Enabled = False
        .lvwDiagnosa.Enabled = False
        .txtNamaDiagnosa.Enabled = False
        .txtDokter.Enabled = False
        .dtpTglPeriksa.Enabled = False
        .chkICD9.Value = Checked

        .Show
    End With
    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdKehamilandanKB_Click()

    With frmDataKehamilandanKB
    .Show
        strSQL = "SELECT dbo.RegistrasiRJ.IdDokter, dbo.DataPegawai.NamaLengkap " & _
        " FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
        " WHERE (dbo.RegistrasiRJ.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
        Call msubRecFO(rs, strSQL)
    
        If Not rs.EOF Then
            .txtPemeriksaKehamilan.Text = rs(1).Value
            .txtPemeriksaKB.Text = rs(1).Value
            mstrKdDokter = rs(0).Value
            .txtKdDokterKB = mstrKdDokter
            .txtKdDokterKehamilan = mstrKdDokter
            .fraDokterKehamilan.Visible = False
            .fraDokterKB.Visible = False
        Else
            mstrKdDokter = ""
        End If
    End With
End Sub

Private Sub cmdLanjutkanPelayananTindakan_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUsernamePelayananTindakan.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
     MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUsernamePelayananTindakan.Text = ""
    txtPasswordPelayananTindakan.Text = ""
    txtUsernamePelayananTindakan.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUsernamePelayananTindakan.Text
    strPassEn = txtPasswordPelayananTindakan.Text
    strPassEn = Crypt(txtPasswordPelayananTindakan)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUsernamePelayananTindakan.Text) = UCase(rs!UserName) And txtPasswordPelayananTindakan.Text = Crypt(rs!Password) Then
                                                                             
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananTindakan')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassPelayananTindakan.Visible = False
                
                chkBelumBayar.Enabled = True
                cmdUbahPT.Enabled = True
                cmdHapusDataPT.Enabled = True
                cmdTambahPT.Enabled = True
                
                txtUsernamePelayananTindakan.Text = ""
                txtPasswordPelayananTindakan.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUsernamePelayananTindakan.Text = ""
                txtPasswordPelayananTindakan.Text = ""
                txtUsernamePelayananTindakan.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUsernamePelayananTindakan.Text = ""
            txtPasswordPelayananTindakan.Text = ""
            txtUsernamePelayananTindakan.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUsernamePelayananTindakan.Text = ""
        txtPasswordPelayananTindakan.Text = ""
        txtUsernamePelayananTindakan.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatCK_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatCK.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatCK.Text = ""
    txtPassRiwayatCK.Text = ""
    txtUserRiwayatCK.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatCK.Text
    strPassEn = txtPassRiwayatCK.Text
    strPassEn = Crypt(txtPassRiwayatCK)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatCK.Text) = UCase(rs!UserName) And txtPassRiwayatCK.Text = Crypt(rs!Password) Then
                                                                                               
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananCatatanKlinis')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatCK.Visible = False
            
                cmdKehamilandanKB.Enabled = True
                cmdUbahCatatanKlinis.Enabled = True
                cmdHapusCatataKlinis.Enabled = True
                cmdTambahCatatanKlinis.Enabled = True
                
                txtUserRiwayatCK.Text = ""
                txtPassRiwayatCK.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatCK.Text = ""
                txtPassRiwayatCK.Text = ""
                txtUserRiwayatCK.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatCK.Text = ""
            txtPassRiwayatCK.Text = ""
            txtUserRiwayatCK.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatCK.Text = ""
        txtPassRiwayatCK.Text = ""
        txtUserRiwayatCK.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatCM_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatCM.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatCM.Text = ""
    txtPassCM.Text = ""
    txtUserRiwayatCM.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatCM.Text
    strPassEn = txtPassCM.Text
    strPassEn = Crypt(txtPassCM)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatCM.Text) = UCase(rs!UserName) And txtPassCM.Text = Crypt(rs!Password) Then
                                       
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananCatatanMedis')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatCM.Visible = False
            
                cmdCetakCatatanMedis.Enabled = True
                cmdUbahCatatanMedis.Enabled = True
                cmdHapusCatatanMedis.Enabled = True
                cmdTambahCatatanMedis.Enabled = True
                
                txtUserRiwayatCM.Text = ""
                txtPassCM.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatCM.Text = ""
                txtPassCM.Text = ""
                txtUserRiwayatCM.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatCM.Text = ""
            txtPassCM.Text = ""
            txtUserRiwayatCM.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatCM.Text = ""
        txtPassCM.Text = ""
        txtUserRiwayatCM.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatDiagnosa_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatDiagnosa.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatDiagnosa.Text = ""
    txtPassRiwayatDiagnosa.Text = ""
    txtUserRiwayatDiagnosa.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatDiagnosa.Text
    strPassEn = txtPassRiwayatDiagnosa.Text
    strPassEn = Crypt(txtPassRiwayatDiagnosa)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatDiagnosa.Text) = UCase(rs!UserName) And txtPassRiwayatDiagnosa.Text = Crypt(rs!Password) Then
                                           
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananDiagnosa')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatDiagnosa.Visible = False
                
                chkTampil.Enabled = True
                cmdCetakDiagnosa.Enabled = True
                cmdICD9.Enabled = True
                cmdDelDiagnosa.Enabled = True
                cmdTambahDiagnosa.Enabled = True
                
                txtUserRiwayatDiagnosa.Text = ""
                txtPassRiwayatDiagnosa.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatDiagnosa.Text = ""
                txtPassRiwayatDiagnosa.Text = ""
                txtUserRiwayatDiagnosa.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatDiagnosa.Text = ""
            txtPassRiwayatDiagnosa.Text = ""
            txtUserRiwayatDiagnosa.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatDiagnosa.Text = ""
        txtPassRiwayatDiagnosa.Text = ""
        txtUserRiwayatDiagnosa.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatHasilPenunjang_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatHasilPenunjang.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatHasilPenunjang.Text = ""
    txtPassRiwayatHasilPenunjang.Text = ""
    txtUserRiwayatHasilPenunjang.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatHasilPenunjang.Text
    strPassEn = txtPassRiwayatHasilPenunjang.Text
    strPassEn = Crypt(txtPassRiwayatHasilPenunjang)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatHasilPenunjang.Text) = UCase(rs!UserName) And txtPassRiwayatHasilPenunjang.Text = Crypt(rs!Password) Then
                                                 
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananHasilPemeriksaan')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatHasilPenunjang.Visible = False
                
                cmdCetakResume.Enabled = True
                cmdCetakHasilPemeriksaan.Enabled = True
                
                txtUserRiwayatHasilPenunjang.Text = ""
                txtPassRiwayatHasilPenunjang.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatHasilPenunjang.Text = ""
                txtPassRiwayatHasilPenunjang.Text = ""
                txtUserRiwayatHasilPenunjang.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatHasilPenunjang.Text = ""
            txtPassRiwayatHasilPenunjang.Text = ""
            txtUserRiwayatHasilPenunjang.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatHasilPenunjang.Text = ""
        txtPassRiwayatHasilPenunjang.Text = ""
        txtUserRiwayatHasilPenunjang.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatKecelakaan_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatKecelakaan.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatKecelakaan.Text = ""
    txtPassRiwayatKecelakaan.Text = ""
    txtUserRiwayatKecelakaan.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatKecelakaan.Text
    strPassEn = txtPassRiwayatKecelakaan.Text
    strPassEn = Crypt(txtPassRiwayatKecelakaan)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatKecelakaan.Text) = UCase(rs!UserName) And txtPassRiwayatKecelakaan.Text = Crypt(rs!Password) Then
                                                
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananKecelakaan')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatKecelakaan.Visible = False
                
                txtUserRiwayatKecelakaan.Text = ""
                txtPassRiwayatKecelakaan.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatKecelakaan.Text = ""
                txtPassRiwayatKecelakaan.Text = ""
                txtUserRiwayatKecelakaan.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatKecelakaan.Text = ""
            txtPassRiwayatKecelakaan.Text = ""
            txtUserRiwayatKecelakaan.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatKecelakaan.Text = ""
        txtPassRiwayatKecelakaan.Text = ""
        txtUserRiwayatKecelakaan.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatKonsul_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatKonsul.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatKonsul.Text = ""
    txtPassRiwayatKonsul.Text = ""
    txtUserRiwayatKonsul.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatKonsul.Text
    strPassEn = txtPassRiwayatKonsul.Text
    strPassEn = Crypt(txtPassRiwayatKonsul)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatKonsul.Text) = UCase(rs!UserName) And txtPassRiwayatKonsul.Text = Crypt(rs!Password) Then
                                                 
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananKonsul')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatKonsul.Visible = False
                
                cmdHapusKonsul.Enabled = True
                cmdTambahKonsul.Enabled = True
                
                txtUserRiwayatKonsul.Text = ""
                txtPassRiwayatKonsul.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatKonsul.Text = ""
                txtPassRiwayatKonsul.Text = ""
                txtUserRiwayatKonsul.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatKonsul.Text = ""
            txtPassRiwayatKonsul.Text = ""
            txtUserRiwayatKonsul.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatKonsul.Text = ""
        txtPassRiwayatKonsul.Text = ""
        txtUserRiwayatKonsul.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatPemeriksaan_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatPemeriksaan.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatPemeriksaan.Text = ""
    txtPassRiwayatPemeriksaan.Text = ""
    txtUserRiwayatPemeriksaan.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatPemeriksaan.Text
    strPassEn = txtPassRiwayatPemeriksaan.Text
    strPassEn = Crypt(txtPassRiwayatPemeriksaan)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatPemeriksaan.Text) = UCase(rs!UserName) And txtPassRiwayatPemeriksaan.Text = Crypt(rs!Password) Then
                                                 
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananRiwayatPemeriksaan')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatPemeriksaan.Visible = False
                
                cmdCetakRP.Enabled = True
                
                txtUserRiwayatPemeriksaan.Text = ""
                txtPassRiwayatPemeriksaan.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatPemeriksaan.Text = ""
                txtPassRiwayatPemeriksaan.Text = ""
                txtUserRiwayatPemeriksaan.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatPemeriksaan.Text = ""
            txtPassRiwayatPemeriksaan.Text = ""
            txtUserRiwayatPemeriksaan.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatPemeriksaan.Text = ""
        txtPassRiwayatPemeriksaan.Text = ""
        txtUserRiwayatPemeriksaan.SetFocus
    End If
End Sub

Private Sub cmdLanjutkanRiwayatTM_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserRiwayatTM.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserRiwayatTM.Text = ""
    txtPassRiwayatTM.Text = ""
    txtUserRiwayatTM.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserRiwayatTM.Text
    strPassEn = txtPassRiwayatTM.Text
    strPassEn = Crypt(txtPassRiwayatTM)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserRiwayatTM.Text) = UCase(rs!UserName) And txtPassRiwayatTM.Text = Crypt(rs!Password) Then
                                                 
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananTindakanMedis')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassRiwayatTM.Visible = False
                
                cmdHapusTM.Enabled = True
                cmdTambahTM.Enabled = True
                
                txtUserRiwayatTM.Text = ""
                txtPassRiwayatTM.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserRiwayatTM.Text = ""
                txtPassRiwayatTM.Text = ""
                txtUserRiwayatTM.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserRiwayatTM.Text = ""
            txtPassRiwayatTM.Text = ""
            txtUserRiwayatTM.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserRiwayatTM.Text = ""
        txtPassRiwayatTM.Text = ""
        txtUserRiwayatTM.SetFocus
    End If
End Sub

Private Sub cmdReturObat_Click()
    On Error GoTo Errload
    If dgObatAlkes.ApproxCount <= 0 Then Exit Sub
    
    
    If dgObatAlkes.Columns("Status Bayar").Value = "Sudah DiBayar" Then
        MsgBox "Obat sudah dibayar", vbCritical, "Validasi"
        Exit Sub
    End If
    
    If dgObatAlkes.Columns("KdRuangan") = mstrKdRuangan Then
        strSQL = "select JmlBarang from pemakaianALkes where noPendaftaran ='" & mstrNoPen & "'"
        Call msubRecFO(rs, strSQL)
        If (rs.EOF = False) Then
            strSQL = "select SUM(JmlBarang) from pemakaianALkes where noPendaftaran ='" & mstrNoPen & "'"
            Call msubRecFO(rsC, strSQL)
            If (rsC(0).Value <> 0) Then
                frmReturPemakaianObatAlkesv2.Show
             Else
                MsgBox "Barang telah di retur Seluruhnya"
            End If
        Else
            MsgBox "Pasien belum menggunakan Obat Alkes"
        End If
    Else
        MsgBox "Retur harus sesuai dengan ruangan input", vbCritical
    End If
    Exit Sub
Errload:
    Call msubPesanError

'    On Error GoTo errLoad
'    strSQL = "select JmlBarang from pemakaianALkes where noPendaftaran ='" & mstrNoPen & "'"
'    Call msubRecFO(rs, strSQL)
'    If (rs.EOF = False) Then
'        strSQL = "select SUM(JmlBarang) from pemakaianALkes where noPendaftaran ='" & mstrNoPen & "'"
'        Call msubRecFO(rsC, strSQL)
'        If (rsC(0).Value <> 0) Then
'            frmReturPemakaianObatAlkesv2.Show
'         Else
'            MsgBox "Barang telah di retur Seluruhnya"
'        End If
'    Else
'        MsgBox "Pasien belum menggunakan Obat Alkes"
'    End If
'    Exit Sub
'errLoad:
'    Call msubPesanError
    
End Sub

Private Sub cmdRiwayatResep_Click()
    cmdEditData.Enabled = False
    cmdUbahOA.Enabled = False
    cmdHapusDataPOA.Enabled = False
    cmdTambahPOA.Enabled = False
    cmdRiwayatResep.Enabled = False
    cmdTutup.Enabled = False
    chkAlergi.Enabled = False
    
    
    'dgRiwayatResepPasien.Visible = True
    fraRiwayatResep.Visible = True
    
    fraRiwayatResep.Top = 840
    fraRiwayatResep.Left = 120
   Call subLoadDataRiwayatResepPasien
End Sub

Public Sub subLoadDataRiwayatResepPasien()
    On Error GoTo Errload

'    strSQL = "SELECT *" & _
'        " FROM V_RiwayatReseppasien " & _
'        " WHERE noCM = '" & txtNoCM.Text & "'"

    strSQL = "SELECT *" & _
        " FROM V_RiwayatReseppasien " & _
        " WHERE (nocm = '" & mstrNoCM & "')"
    Call msubRecFO(rs, strSQL)

    Set dgRiwayatResepPasien.DataSource = rs
    
    With dgRiwayatResepPasien
        .Columns(0).Width = 0 'NoCM
        .Columns(1).Width = 0 'NoPendaftaran
        .Columns(2).Width = 0 'NamaLengkap
        .Columns(3).Width = 1000 'NoResep
        .Columns(4).Width = 2500 'TglResep
        .Columns(5).Width = 2500 'Ruangan
        .Columns(6).Width = 3500 'DokterPenulisResep
        .Columns(7).Width = 3000 'NamaObat
        
    End With

    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub cmdSimpanDokter_Click()
    If mstrKdDokter = "" Then
        MsgBox "Pilih dulu dokternya", vbExclamation, "Validasi"
        txtDokter.SetFocus
        Exit Sub
    End If
    bolTampilGrid = False
    
    boolMatikanEventChange = True
    Call cmdBatalDokter_Click
    boolMatikanEventChange = False
    
    Call sp_UbahDokter(dbcmd)
    Call subLoadPelayananDidapat
    fraDokterP.Visible = False
End Sub

Private Sub cmdTambahCatatanKlinis_Click()
On Error GoTo ERRFix
    If Len(txtNoCM.Text) = 0 Then Exit Sub
    'frmCatatanKlinisPasien.Show
    '----------------------------
    With frmCatatanKlinisPasien
        .Show
        
'        If bolStatusTglPeriksaRealTime = True Then
'            .dtpTglPeriksa.Enabled = True
'        Else
'            .dtpTglPeriksa.Enabled = False
'        End If
        
    End With
    '----------------------------
    frmTransaksiPasien.Enabled = False
    
'-------------------------------------- Dayz (Itu mah Buat RI !!!) -----------------------------------
'    strSQL = "SELECT dbo.RegistrasiRI.IdDokter, dbo.DataPegawai.NamaLengkap " & _
'    " FROM dbo.RegistrasiRI INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRI.IdDokter = dbo.DataPegawai.IdPegawai " & _
'    " WHERE (dbo.RegistrasiRI.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"

    strSQL = "SELECT dbo.RegistrasiRJ.IdDokter, dbo.DataPegawai.NamaLengkap " & _
    " FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
    " WHERE (dbo.RegistrasiRJ.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"

    Call msubRecFO(rs, strSQL)

    If Not rs.EOF Then
        frmCatatanKlinisPasien.txtPemeriksa.Text = rs(1).Value
        mstrKdDokter = rs(0).Value
        frmCatatanKlinisPasien.fraDokter.Visible = False
    Else
        mstrKdDokter = ""
    End If

Exit Sub
ERRFix:
    Call msubPesanError
End Sub

'Store procedure untuk mengisi registrasi pasien
Private Sub sp_UbahDokter(ByVal adoCommand As ADODB.Command)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, mstrKdDokter)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(lblTglPelayanan, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dgTindakan.Columns("KdRuangan").Value)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Update_DokterPemeriksaKIR"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam penyimpanan Dokter Pemeriksa pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Update_DokterPemeriksaRI")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Private Sub cmdTambahCatatanMedis_Click()
    If txtNoCM.Text = "" Then Exit Sub
    frmTransaksiPasien.Enabled = False

    With frmCatatanMedikPasien
        strSQL = "SELECT dbo.RegistrasiRI.IdDokter, dbo.DataPegawai.NamaLengkap " & _
        " FROM dbo.RegistrasiRI INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRI.IdDokter = dbo.DataPegawai.IdPegawai " & _
        " WHERE (dbo.RegistrasiRI.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
        Call msubRecFO(rs, strSQL)

        If Not rs.EOF Then
            .txtDokter.Text = rs(1).Value
            mstrKdDokter = rs(0).Value
            mstrKdDokter = rs(0).Value
            intJmlDokter = rs.RecordCount
            .fraDokter.Visible = False
        End If
        
'        If bolStatusTglPeriksaRealTime = True Then
'            .dtpTglPeriksa.Enabled = True
'        Else
'            .dtpTglPeriksa.Enabled = False
'        End If
        
        .Show
    End With
End Sub

Private Sub cmdTambahDiagnosa_Click()
'    On Error GoTo Errload
'
'    Me.Enabled = False
'    bolEditDiagnosa = False
'    With frmPeriksaDiagnosa
'        .Show
'        .txtNoPendaftaran = txtNoPendaftaran.Text
'        .txtNoCM = txtNoCM.Text
'        .txtNamaPasien = txtNamaPasien.Text
'        .txtSex = frmTransaksiPasien.txtSex.Text
'        .txtThn = txtThn.Text
'        .txtBln = txtBln.Text
'        .txtHari = txtHr.Text
'
''        strSQL = "SELECT dbo.RegistrasiRI.IdDokter, dbo.DataPegawai.NamaLengkap " & _
''        " FROM dbo.RegistrasiRI INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRI.IdDokter = dbo.DataPegawai.IdPegawai " & _
''        " WHERE (dbo.RegistrasiRI.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
'        strSQL = "SELECT dbo.RegistrasiRJ.IdDokter, dbo.DataPegawai.NamaLengkap " & _
'        " FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
'        " WHERE (dbo.RegistrasiRJ.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
'
'        Call msubRecFO(rs, strSQL)
'
'        If Not rs.EOF Then
'            .txtDokter.Text = rs(1).Value
'            mstrKdDokter = rs(0).Value
'            intJmlDokter = rs.RecordCount
'            .fraDokter.Visible = False
'        End If
'
'    End With

'2+2=5, diganti dengan versi terbaru
    
    frmPeriksaDiagnosaV2.strLokalNoPendaftaran = txtNoPendaftaran.Text
    frmPeriksaDiagnosaV2.strLokalNoCM = txtNoCM.Text
    frmPeriksaDiagnosaV2.strLokalNamaFormPengirim = Me.Name
    
    frmPeriksaDiagnosaV2.Show
    

    Exit Sub
Errload:
    Me.Enabled = True
    Call msubPesanError
    frmPeriksaDiagnosa.Show
End Sub

Private Sub cmdTambahKonsul_Click()
On Error GoTo Errload
    fraOrder.Visible = True
    optTindakan.Value = False
    optObat.Value = False
Exit Sub
Errload:
    Call msubPesanError

'    On Error GoTo errLoad
'
'    If txtNoCM.Text = "" Then Exit Sub
'
''    frmPasienRujukan.Show
'    frmOrderPelayananKonsul.Show
'    With frmOrderPelayananKonsul
'        .txtNoPendaftaranTM.Text = txtNoPendaftaran.Text
'        .txtNoCMTM.Text = txtNoCM.Text
''        .txtNamaPasien.Text = txtNamaPasien.Text
''        .txtSex.Text = txtSex.Text
''        .txtThn.Text = txtThn.Text
''        .txtBln.Text = txtBln.Text
''        .txtHari.Text = txtHr.Text
'        .dtpTglOrderTM.Value = Now
'        strSQL = "SELECT KdSubInstalasi, IdDokter, Dokter FROM V_DokterPasien WHERE NoPendaftaran = '" & txtNoPendaftaran.Text & "'"
'        Call msubRecFO(dbRst, strSQL)
'        If dbRst.EOF = False Then
'            mstrKdSubInstalasi = dbRst("KdSubInstalasi").Value
'            frmPasienRujukan.txtDokter.Text = dbRst("Dokter").Value
'            mstrKdDokter = dbRst("IdDokter").Value
'            intJmlDokter = dbRst.RecordCount
'            frmPasienRujukan.fraDokter.Visible = False
'        End If
'    End With
'
'    Me.Enabled = False
'    frmOrderPelayananKonsul.Show
'
'    Exit Sub
'errLoad:
'    Call msubPesanError
'    frmPasienRujukan.Show
End Sub

Private Sub cmdTambahPOA_Click()
    On Error GoTo Errload
    Dim tempKode As String
    
    If StatusForm = True Then
       chkAlergi.Value = 0
    Else
    
    End If
    Me.Enabled = False
'    frmPemakaianObatAlkes2.Show
'    frmPemakaianObatAlkes2.txtRP.Text = mstrNamaRuangan
    
    frmPemakaianObatAlkes.NotUseRacikan = True
    frmPemakaianObatAlkes.Show
    frmPemakaianObatAlkes.txtRP.Text = mstrNamaRuangan
    
    
'    strSQL = "SELECT dbo.RegistrasiRI.IdDokter, dbo.DataPegawai.NamaLengkap " & _
'    " FROM dbo.RegistrasiRI INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRI.IdDokter = dbo.DataPegawai.IdPegawai " & _
'    " WHERE (dbo.RegistrasiRI.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
'    Call msubRecFO(rs, strSQL)
'
'
'    If Not rs.EOF Then
''        frmPemakaianObatAlkes2.txtDokter.Text = rs(1).Value
''        frmPemakaianObatAlkes2.dgDokter.Visible = False
'        frmPemakaianObatAlkes.chkDokterPemeriksa.Value = Checked
'
''        frmPemakaianObatAlkes.txtKdDokter.Text = rs("IdDokter").Value
''        frmPemakaianObatAlkes.txtDokter.Text = rs("NamaLengkap").Value
'
'
'        frmPemakaianObatAlkes.dgDokter.Visible = False
'    Else
'        mstrKdDokter = ""
'    End If
    strSQL = "SELECT dbo.RegistrasiRI.IdDokter, dbo.DataPegawai.NamaLengkap " & _
    " FROM dbo.RegistrasiRI INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRI.IdDokter = dbo.DataPegawai.IdPegawai " & _
    " WHERE (dbo.RegistrasiRI.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
    Call msubRecFO(rs, strSQL)

    If Not rs.EOF Then
        tempKode = rs(0).Value
        frmPemakaianObatAlkes.txtDokter.Text = rs(1).Value
        mstrKdDokter = tempKode
        mintJmlDokter = rs.RecordCount
        frmPemakaianObatAlkes.chkDokterPemeriksa.Value = 1
        frmPemakaianObatAlkes.dgDokter.Visible = False
    Else
        mstrKdDokter = ""
        mintJmlDokter = 0
    End If

    Exit Sub
Errload:
    Call msubPesanError
    frmPemakaianObatAlkes.Show
End Sub

Private Sub cmdTambahPT_Click()
On Error GoTo Errload
Dim tempKode As String
    mstrNoPen = txtNoPendaftaran.Text
    mstrNoCM = txtNoCM.Text
''    mstrNoLab = txtNoLab.Text
    If frmDaftarPasienRJ.optPasienPoliklinik.Value = True Then
        mstrNamaDokter = frmDaftarPasienRJ.dgDaftarPasienRJ.Columns("Dokter Pemeriksa")
    Else
    mstrNamaDokter = ""
'        mstrNamaDokter = frmDaftarPasienRJ.dgDaftarPasienRJ.Columns("Dokter Perujuk")
    End If
    
    frmTindakan_New.txtDokter = mstrNamaDokter
    Call frmTindakan_New.dgDokter_DblClick
    frmTindakan_New.Show
    frmTindakan_New.ZOrder 0
    frmTindakan_New.txtNamaFormPengirim.Text = Me.Name
    
    
    If frmDaftarPasienRJ.optPasienPoliklinik.Value = True Then
        strSQL = "SELECT dbo.registrasirj.IdDokter, dbo.DataPegawai.NamaLengkap " & _
                 " FROM dbo.registrasirj INNER JOIN dbo.DataPegawai ON dbo.registrasirj.IdDokter = dbo.DataPegawai.IdPegawai " & _
                 " WHERE (dbo.registrasirj.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
        Call msubRecFO(rs, strSQL)
    
    ''    strSQL = "SELECT dbo.RegistrasiLaboratorium.IdDokter, dbo.DataPegawai.NamaLengkap " & _
    ''        " FROM dbo.RegistrasiLaboratorium INNER JOIN dbo.DataPegawai ON dbo.RegistrasiLaboratorium.IdDokter = dbo.DataPegawai.IdPegawai " & _
    ''        " WHERE (dbo.RegistrasiLaboratorium.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
    ''    Call msubRecFO(rs, strSQL)
        
        If Not rs.EOF Then
            tempKode = rs(0).Value
            frmTindakan_New.txtDokter.Text = rs(1).Value
            mstrKdDokter = tempKode
            mintJmlDokter = rs.RecordCount
            frmTindakan_New.fraDokter.Visible = False
        Else
            mstrKdDokter = ""
            mintJmlDokter = 0
        End If
    End If
'    frmTindakan.chkPerawat.Value = vbUnchecked
     frmTindakan_New.txtNamaPelayanan.SetFocus
    
    Exit Sub
Errload:
    Call msubPesanError
    frmTindakan_New.Show
''    On Error GoTo Errload
''    Dim tempKode As String
'''    Me.Enabled = False
'''    frmTindakan.Show
''
''    strSQL = "SELECT dbo.registrasirj.IdDokter, dbo.DataPegawai.NamaLengkap " & _
''    " FROM dbo.registrasirj INNER JOIN dbo.DataPegawai ON dbo.registrasirj.IdDokter = dbo.DataPegawai.IdPegawai " & _
''    " WHERE (dbo.registrasirj.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
''    Call msubRecFO(rs, strSQL)
''
''    If Not rs.EOF Then
''        tempKode = rs(0).Value
''        frmTindakan.txtDokter.Text = rs(1).Value
''        mstrKdDokter = tempKode
''        mintJmlDokter = rs.RecordCount
''        frmTindakan.fraDokter.Visible = False
''    Else
''        mstrKdDokter = ""
''        mintJmlDokter = 0
''    End If
''
''    frmTindakan.Show
''
''    Exit Sub
''Errload:
''    Call msubPesanError
''    frmTindakan.Show
End Sub

Private Sub cmdTambahTM_Click()
    On Error GoTo errTO
    Me.Enabled = False
    mstrNoPen = txtNoPendaftaran.Text
    mstrNoCM = txtNoCM.Text
    With frmTindakanMedisPasien
        .Show
        .txtNoPendaftaran.Text = mstrNoPen
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = txtNamaPasien.Text
        If Left(txtSex.Text, 1) = "P" Then
            .txtSex.Text = "Perempuan"
        Else
            .txtSex.Text = "Laki-Laki"
        End If
        .txtThn.Text = txtThn.Text
        .txtBln.Text = txtBln.Text
        .txtHr.Text = txtHr.Text
        strSQL = "Select NamaSubInstalasi From SubInstalasi Where KdSubInstalasi='" & mstrKdSubInstalasi & "'"
        Set rs = Nothing
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then .txtSubInstalasi.Text = rs(0)
    End With
    Exit Sub
errTO:
    Call msubPesanError
    Me.Enabled = True
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub cmdTutup2_Click()
  fraRiwayatResep.Visible = False
  cmdEditData.Enabled = True
  cmdUbahOA.Enabled = True
  cmdHapusDataPOA.Enabled = True
  cmdTambahPOA.Enabled = True
  cmdRiwayatResep.Enabled = True
  cmdTutup.Enabled = True
  chkAlergi.Enabled = True
End Sub

Private Sub cmdTutupRiwayatCK_Click()
    txtUserRiwayatCK.Text = ""
    txtPassRiwayatCK.Text = ""
End Sub

Private Sub cmdTutupRiwayatCM_Click()
    txtUserRiwayatCM.Text = ""
    txtPassCM.Text = ""
End Sub

Private Sub cmdTutupRiwayatDiagnosa_Click()
    txtUserRiwayatDiagnosa.Text = ""
    txtPassRiwayatDiagnosa.Text = ""
End Sub

Private Sub cmdTutupRiwayatHasilPenunjang_Click()
    txtUserRiwayatHasilPenunjang.Text = ""
    txtPassRiwayatHasilPenunjang.Text = ""
End Sub

Private Sub cmdTutupRiwayatKecelakaan_Click()
    txtUserRiwayatKecelakaan.Text = ""
    txtPassRiwayatKecelakaan.Text = ""
End Sub

Private Sub cmdTutupRiwayatKonsul_Click()
    txtUserRiwayatKonsul.Text = ""
    txtPassRiwayatKonsul.Text = ""
End Sub

Private Sub cmdTutupRiwayatPemeriksaan_Click()
    txtUserRiwayatPemeriksaan.Text = ""
    txtPassRiwayatPemeriksaan.Text = ""
End Sub

Private Sub cmdTutupRiwayatTM_Click()
    txtUserRiwayatTM.Text = ""
    txtPassRiwayatTM.Text = ""
End Sub

Private Sub cmdUbahCatatanKlinis_Click()
If dgCatatanKlinis.ApproxCount = 0 Then Exit Sub
If dgCatatanKlinis.Columns("Ruang Pemeriksaan").Value <> mstrNamaRuangan Then
        MsgBox "Catatan klinis yang didapat di ruangan lain tidak dapat diubah di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
Me.Enabled = False
With frmCatatanKlinisPasien
    .Show
    
    .dtpTglPeriksa.Value = dgCatatanKlinis.Columns("TglPeriksa").Value
    .txtPemeriksa.Text = dgCatatanKlinis.Columns("Pemeriksa").Value
    mstrKdDokter = dgCatatanKlinis.Columns("IdPegawai").Value
    If dgCatatanKlinis.Columns("TekananDarah") = "" Or IsNull(dgCatatanKlinis.Columns("TekananDarah")) Then
        .txtTekananDarah.Text = ""
    Else
        .txtTekananDarah.Text = dgCatatanKlinis.Columns("TekananDarah").Value
    End If
    If dgCatatanKlinis.Columns("Pernapasan") = "" Or IsNull(dgCatatanKlinis.Columns("Pernapasan")) Then
        .txtPernafasan.Text = ""
    Else
        .txtPernafasan.Text = dgCatatanKlinis.Columns("Pernapasan").Value
    End If
    If dgCatatanKlinis.Columns("Nadi") = "" Or IsNull(dgCatatanKlinis.Columns("Nadi")) Then
        .TxtNadi.Text = ""
    Else
        .TxtNadi.Text = dgCatatanKlinis.Columns("Nadi").Value
    End If
    If dgCatatanKlinis.Columns("Suhu") = "" Or IsNull(dgCatatanKlinis.Columns("Suhu")) Then
        .txtSuhu.Text = ""
    Else
        .txtSuhu.Text = dgCatatanKlinis.Columns("Suhu").Value
    End If
    If dgCatatanKlinis.Columns("BeratTinggiBadan") = "" Or IsNull(dgCatatanKlinis.Columns("BeratTinggiBadan")) Then
        .meBeratTingi.Text = "___/___"
    Else
        .meBeratTingi.Text = dgCatatanKlinis.Columns("BeratTinggiBadan").Value
    End If
    If dgCatatanKlinis.Columns("Kesadaran") = "" Or IsNull(dgCatatanKlinis.Columns("Kesadaran")) Then
        .dcKesadaran.BoundText = ""
    Else
        strSQLx = "Select KdKesadaran from Kesadaran where NamaKesadaran='" & dgCatatanKlinis.Columns("Kesadaran").Value & "'"
        Call msubRecFO(rsx, strSQLx)
        If rsx.EOF = False Then .dcKesadaran.BoundText = rsx(0).Value
        
    End If
    
    If dgCatatanKlinis.Columns("Keterangan") = "" Or IsNull(dgCatatanKlinis.Columns("Keterangan")) Then
        .txtketerangan.Text = ""
    Else
        .txtketerangan.Text = dgCatatanKlinis.Columns("Keterangan").Value
    End If
    
    If dgCatatanKlinis.Columns("IdParamedis") = "" Or IsNull(dgCatatanKlinis.Columns("IdParamedis")) Then
        .dcPerawat.BoundText = ""
    Else
        .dcPerawat.BoundText = dgCatatanKlinis.Columns("IdParamedis").Value
    End If
    
    If dgCatatanKlinis.Columns("GCSE") = "" Or IsNull(dgCatatanKlinis.Columns("GCSE")) Then
        .txtGCSE.Text = ""
    Else
        .txtGCSE.Text = dgCatatanKlinis.Columns("GCSE").Value
    End If
    
    If dgCatatanKlinis.Columns("GCSF") = "" Or IsNull(dgCatatanKlinis.Columns("GCSF")) Then
        .txtGCSF.Text = ""
    Else
        .txtGCSF.Text = dgCatatanKlinis.Columns("GCSF").Value
    End If
    
    If dgCatatanKlinis.Columns("GCSM") = "" Or IsNull(dgCatatanKlinis.Columns("GCSM")) Then
        .txtGCSM.Text = ""
    Else
        .txtGCSM.Text = dgCatatanKlinis.Columns("GCSM").Value
    End If
    
    .txtNoPendaftaran = dgCatatanKlinis.Columns("NoPendaftaran").Value
        .txtNoCM = dgCatatanKlinis.Columns("NoCM").Value
        .txtNamaPasien = txtNamaPasien.Text
        .txtSex.Text = txtSex.Text
        .txtThn = txtThn.Text
        .txtBln = txtBln.Text
        .txtHari = txtHr.Text
    

'    strSQL = "SELECT  IdPegawai, [Nama Pemeriksa]" & _
'    " FROM V_DaftarPemeriksaPasien " & _
'    " WHERE (IdPegawai = '" & mstrKdDokter & "')"
'    Call msubRecFO(dbRst, strSQL)
'    If rs.EOF = False Then
'        txtPemeriksa.Text = dbRst(1).Value
'        mstrKdDokter = dbRst(0).Value
'    Else
'        mstrKdDokter = ""
'        txtPemeriksa.Text = ""
'    End If
    .fraDokter.Visible = False

End With
End Sub

Private Sub cmdUbahCatatanMedis_Click()
If dgCatatanMedis.ApproxCount = 0 Then Exit Sub
If dgCatatanMedis.Columns("RuangPemeriksaan").Value <> mstrNamaRuangan Then
        MsgBox "Catatan medis yang didapat di ruangan lain tidak dapat diubah di ruangan ini", vbCritical, "Validasi"
        Exit Sub
    End If
Me.Enabled = False
With frmCatatanMedikPasien
    .Show
   
    .dtpTglPeriksa.Value = dgCatatanMedis.Columns("TglPeriksa").Value
    
    If dgCatatanMedis.Columns("KeluhanUtama") = "" Or IsNull(dgCatatanMedis.Columns("KeluhanUtama")) Then
        .txtKeluhanUtama.Text = ""
    Else
        .txtKeluhanUtama.Text = dgCatatanMedis.Columns("KeluhanUtama").Value
    End If
    If dgCatatanMedis.Columns("Pengobatan") = "" Or IsNull(dgCatatanMedis.Columns("Pengobatan")) Then
        .txtPengobatan.Text = ""
    Else
        .txtPengobatan.Text = dgCatatanMedis.Columns("Pengobatan").Value
    End If
    If dgCatatanMedis.Columns("Keterangan") = "" Or IsNull(dgCatatanMedis.Columns("Keterangan")) Then
        .txtketerangan.Text = ""
    Else
        .txtketerangan.Text = dgCatatanMedis.Columns("Keterangan").Value
    End If
    
    If dgCatatanMedis.Columns("KdTriase") = "" Or IsNull(dgCatatanMedis.Columns("KdTriase")) Then
        .dcTriase.BoundText = ""
    Else
       .dcTriase.BoundText = dgCatatanMedis.Columns("KdTriase").Value
        
    End If
    If dgCatatanMedis.Columns("KdImunisasi") = "" Or IsNull(dgCatatanMedis.Columns("KdImunisasi")) Then
        .dcImunisasi.BoundText = ""
    Else
       .dcImunisasi.BoundText = dgCatatanMedis.Columns("KdImunisasi").Value
        
    End If
    If dgCatatanMedis.Columns("KdAlergi") = "" Or IsNull(dgCatatanMedis.Columns("KdAlergi")) Then
        .dcAlergi.BoundText = ""
    Else
       .dcAlergi.BoundText = dgCatatanMedis.Columns("KdAlergi").Value
        
    End If
    If dgCatatanMedis.Columns("Catatan Medis Keluarga") = "" Or IsNull(dgCatatanMedis.Columns("Catatan Medis Keluarga")) Then
        .txtCatatanMedisKeluarga.Text = ""
    Else
        .txtCatatanMedisKeluarga.Text = dgCatatanMedis.Columns("Catatan Medis Keluarga").Value
    End If

    
'    If dgCatatanMedis.Columns("IdParamedis") = "" Or IsNull(dgCatatanMedis.Columns("IdParamedis")) Then
'        .dcPerawat.BoundText = ""
'    Else
'        .dcPerawat.BoundText = dgCatatanMedis.Columns("IdParamedis").Value
'    End If
    
    .txtNoPendaftaran = dgCatatanMedis.Columns("NoPendaftaran").Value
        .txtNoCM = dgCatatanMedis.Columns("NoCM").Value
        .txtNamaPasien = txtNamaPasien.Text
        .txtSex.Text = txtSex.Text
        .txtThn = txtThn.Text
        .txtBln = txtBln.Text
        .txtHari = txtHr.Text
    

    strSQL = "SELECT  IdPegawai, [Nama Pemeriksa]" & _
    " FROM V_DaftarPemeriksaPasien " & _
    " WHERE (IdPegawai = '" & dgCatatanMedis.Columns("IdDokter").Value & "')"
    Call msubRecFO(dbRst, strSQL)
    If rs.EOF = False Then
        .txtDokter.Text = dbRst(1).Value
        mstrKdDokter = dbRst(0).Value
    Else
        mstrKdDokter = ""
        .txtDokter.Text = ""
    End If
    .fraDokter.Visible = False

End With
End Sub

Private Sub cmdUbahOA_Click()
    On Error GoTo Errload

    If dgObatAlkes.ApproxCount = 0 Then Exit Sub
    If dgObatAlkes.Columns("Status Bayar").Value = "Sudah DiBayar" Then
        MsgBox "Pelayanan yang sudah dibayar tidak dapat diubah", vbCritical, "Validasi"
        Exit Sub
    ElseIf dgObatAlkes.Columns("Ruang Pelayanan").Value <> mstrNamaRuangan Then
        MsgBox "Pelayanan yang didapat di ruangan lain tidak dapat diubah di ruangan ini", vbCritical
        Exit Sub
    End If
    With frmUpdateBiayaPelayananOA
        .txtNoPendaftaran = txtNoPendaftaran.Text
        strKodePelayananRS = dgObatAlkes.Columns(12).Value
        Call .txtNoPendaftaran_KeyPress(13)
    End With

    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub cmdUbahPT_Click()
    On Error GoTo Errload

    If dgTindakan.ApproxCount = 0 Then Exit Sub
    If dgTindakan.Columns("Status Bayar").Value = "Sudah DiBayar" Then
        MsgBox "Pelayanan yang sudah dibayar tidak dapat diubah", vbCritical, "Validasi"
        Exit Sub
    ElseIf dgTindakan.Columns("Ruang Pelayanan").Value <> mstrNamaRuangan Then
        MsgBox "Pelayanan yang didapat di ruangan lain tidak dapat diubah di ruangan ini", vbCritical
        Exit Sub
    End If
    With frmUpdateBiayaPelayanan
        .txtNoPendaftaran = txtNoPendaftaran.Text
        strKodePelayananRS = dgTindakan.Columns(12).Value
        Call .txtNoPendaftaran_KeyPress(13)
    End With

    Exit Sub
Errload:
    Call msubPesanError
End Sub



Private Sub dgCatatanKlinis_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgCatatanKlinis
    WheelHook.WheelHook dgCatatanKlinis
End Sub

Private Sub dgCatatanKlinis_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdTambahCatatanKlinis.SetFocus
End Sub

Private Sub dgCatatanMedis_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgCatatanMedis
    WheelHook.WheelHook dgCatatanMedis
End Sub

Private Sub dgCatatanMedis_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdTambahCatatanMedis.SetFocus
End Sub

Private Sub dgDokter_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgDokter
    WheelHook.WheelHook dgDokter
End Sub

Private Sub dgDokter_DblClick()
    Call dgDokter_KeyPress(13)
End Sub

Private Sub dgDokter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If intJmlDokter = 0 Then Exit Sub
        txtDokter.Text = dgDokter.Columns(1).Value
        mstrKdDokter = dgDokter.Columns(0).Value
        If mstrKdDokter = "" Then
            MsgBox "Pilih dulu Dokter yang akan menangani Pasien", vbCritical, "Validasi"
            txtDokter.Text = ""
            dgDokter.SetFocus
            Exit Sub
        End If
        cmdSimpanDokter.SetFocus
    End If
End Sub

Private Sub dgHasilPemeriksaan_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgHasilPemeriksaan
    WheelHook.WheelHook dgHasilPemeriksaan
End Sub

Private Sub dgHasilPemeriksaan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdCetakHasilPemeriksaan.SetFocus
End Sub

Private Sub dgKecelakaan_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgKecelakaan
    WheelHook.WheelHook dgKecelakaan
End Sub

Private Sub dgKonsul_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgKonsul
    WheelHook.WheelHook dgKonsul
End Sub

Private Sub dgKonsul_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdTambahKonsul.SetFocus
End Sub

Private Sub dgObatAlkes_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgObatAlkes
    WheelHook.WheelHook dgObatAlkes
End Sub

Private Sub dgObatAlkes_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdTambahPOA.SetFocus
End Sub

Private Sub dgRiwayatDiagnosa_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgRiwayatDiagnosa
    WheelHook.WheelHook dgRiwayatDiagnosa
End Sub

Private Sub dgRiwayatDiagnosa_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdTambahDiagnosa.SetFocus
End Sub

Private Sub dgRiwayatOperasi_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgRiwayatOperasi
    WheelHook.WheelHook dgRiwayatOperasi
End Sub

Private Sub dgRiwayatPemeriksaan_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgRiwayatPemeriksaan
    WheelHook.WheelHook dgRiwayatPemeriksaan
End Sub

Private Sub dgRiwayatPemeriksaan_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdCetakRP.SetFocus
End Sub

Private Sub dgTindakan_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgTindakan
    WheelHook.WheelHook dgTindakan
End Sub

Private Sub dgTindakan_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdTambahPT.SetFocus
End Sub

Private Sub dgTindakan_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error Resume Next
    If dgTindakan.ApproxCount = 0 Then Exit Sub
    If bolTampilGrid = False Then bolTampilGrid = True: Exit Sub

End Sub

Public Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Errload

    Dim strCtrlKey As String
    strCtrlKey = (Shift + vbCtrlMask)
    Select Case KeyCode
    
        Case vbKeyF1
            strnoresep = dgObatAlkes.Columns("NoResep")
            If strnoresep = "" Then Exit Sub
            strCetak = "Lengkap" ' Cek Ctrl+F1
                If strjenispasien <> "UMUM" Then Call PostingHutangPenjaminPasien_AU("A")
'                    frm_cetak_StrukResepSementara.Show
                    strDiskon = 0
                    frm_cetak_RincianBiaya_2.Show
    
        Case vbKey1
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 0
        Case vbKey2
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 1
        Case vbKey3
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 2
        Case vbKey4
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 3
        Case vbKey5
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 4
        Case vbKey6
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 5
        Case vbKey7
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 6
        Case vbKey8
            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 7
            '        Case vbKey9
            '            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 8
            '        Case vbKey0
            '            If strCtrlKey = 4 Then sstTP.SetFocus: sstTP.Tab = 9
        Case vbKeyF5
            Call subLoadPelayananDidapat
            Call subPemakaianObatAlkes
            Call subLoadRiwayatCatatanKlinis
            Call subLoadRiwayatCatatanMedis
            Call subLoadRiwayatDiagnosa(False)
            
            Call subLoadRiwayatOperasi
            Call subLoadRiwayatKonsul
            Call subLoadRiwayatKecelakaan
            Call subLoadRiwayatPemeriksaan(False)
            Call subLoadRiwayatHasilPemeriksaan
            Call subLoadRiwayatHasilPemeriksaanLis
            Call subLoadRiwayatPemeriksaanECG
            '            Call subLoadPemakaianBahan
            '            Call subLoadReturPemakaianObatAlkes
        Case vbKeyF2
'            If strCtrlKey = 4 Then
'                If dgTindakan.ApproxCount = 0 Then Exit Sub
'
'                strFilterDokter = "WHERE NamaDokter like '%" & txtDokter.Text & "%'"
'                mstrKdDokter = ""
'                Call subLoadDokter
'
'                fraDokterP.Visible = True
'                txtDokter.SetFocus
'
'                lblNamaPelayanan.Caption = dgTindakan.Columns("JenisPelayanan")
'                lblTglPelayanan.Caption = dgTindakan.Columns("TglPelayanan")
'
'            End If
        Case vbKey0
        
    End Select

    Exit Sub
Errload:
    Call msubPesanError
End Sub



Private Sub Form_Load()
    IsActive = True
    Call centerForm(Me, MDIUtama)
'    Call PlayFlashMovie(Me)
    Call subLoadPelayananDidapat
    Call subPemakaianObatAlkes
    Call subLoadRiwayatCatatanKlinis
    Call subLoadRiwayatCatatanMedis
    Call subLoadRiwayatDiagnosa(False)
    Call subLoadRiwayatKecelakaan
    Call subLoadRiwayatOperasi
    Call subLoadRiwayatKonsul
    Call subLoadRiwayatPemeriksaan(False)
    Call subLoadRiwayatHasilPemeriksaan
    Call subLoadRiwayatPemeriksaanECG
    Call subLoadHapusPelayananDidapat
'    Call subLoadRiwayatHasilPemeriksaanLis
    Call dcSource
    
    dgAlergi.Visible = False
    fraRiwayatResep.Visible = False
    'dgRiwayatResepPasien.Visible = False
    '    Call subLoadPemakaianBahan
    '    Call subLoadReturPemakaianObatAlkes
    strNavigasi = frmDaftarPasienRJ.dgDaftarPasienRJ.ApproxCount
    sstTP.Tab = 0
    Call sstTP_Click(0)
'    If mblnAdmin = True Then
'        cmdHapusDataPT.Enabled = True
'        cmdHapusDataPOA.Enabled = True
'        cmdHapusCatataKlinis.Enabled = True
'        cmdHapusCatatanMedis.Enabled = True
'        cmdHapusKonsul.Enabled = True
'        cmdUbahPT.Enabled = True
'        cmdUbahOA.Enabled = True
'        '        cmdHapusPemakaianBahan.Enabled = True
'    Else
'        cmdHapusDataPT.Enabled = False
'        cmdHapusDataPOA.Enabled = False
'        cmdHapusCatataKlinis.Enabled = False
'        cmdHapusCatatanMedis.Enabled = False
'        cmdHapusKonsul.Enabled = False
'        cmdUbahPT.Enabled = False
'        cmdUbahOA.Enabled = False
'        '        cmdHapusPemakaianBahan.Enabled = False
'    End If

    cmdTambahPOA.Enabled = True
    If mblnOperator = True Then
        cmdTambahPOA.Enabled = False
    End If
    
    strSQL = "select value from SettingGlobal where prefix='KdKategoriUserAdmin'"
    Call msubRecFO(rsa1, strSQL)
        
    If rsa1.EOF = False Then
        subKdKategoryUser = rsa1(0).Value
    Else
        subKdKategoryUser = "01"
    End If
    '==== DITAMBAH TGL 25 JULI 2017 UNTUK NGECEK TINDAKAN YANG UDA DI BAYAR YANG MANA AJA
    Call chkBelumBayar_Click
    '==== END
   '-----------------------------------------------------------------------------------------
'    strSQL = "select * from MappingUserLoginToObjectModul where IdPegawai='" & strIDPegawai & "'"
'    Call msubRecFO(rs, strSQL)
'
'    If rs.EOF Then
'        frmUsPassPelayananTindakan.Visible = True
'        frmUsPassOA.Visible = True
'
'        chkBelumBayar.Enabled = False
'        cmdUbahPT.Enabled = False
'        cmdHapusDataPT.Enabled = False
'        cmdTambahPT.Enabled = False
'
'        chkAlergi.Enabled = False
'        cmdReturObat.Enabled = False
'        cmdRiwayatResep.Enabled = False
'        cmdHapusDataPOA.Enabled = False
'        cmdTambahPOA.Enabled = False
'
'
'    Else
'        frmUsPassPelayananTindakan.Visible = False
'        frmUsPassOA.Visible = False
'    End If

    bolTampilGrid = True
    
    'DTPickerAwal.Value = DateAdd.
End Sub


Public Sub subLoadHapusPelayananDidapat(Optional ByVal filterBelumBayar As Boolean)
On Error GoTo Errload
    
'    If Not filterBelumBayar Then
        strSQL = "SELECT * from HistoryBatalPelayanan where nopendaftaran = '" & mstrNoPen & "'"
'    Else
'        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
'        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
'        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator FROM V_BiayaPelayananTindakan WHERE " _
'        & "NoPendaftaran='" & mstrNoPen & "' AND [Status Bayar] = 'Belum Dibayar' ORDER BY TglPelayanan"
'    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set DataGrid1.DataSource = rs
    With DataGrid1
        .Columns(0).Width = 0
        .Columns(1).Width = 2000
        .Columns(1).Caption = "Ruangan Menghapus"
        .Columns(2).Width = 2000
        .Columns(2).Caption = "Tanggal Pelayanan"
        .Columns(3).Width = 1600
        .Columns(3).Caption = "Nama Pelayanan"
        .Columns(4).Width = 2000
        .Columns(4).Caption = "Ruang Pelayanan"
        .Columns(5).Width = 1000
        .Columns(5).Caption = "Kelas"
        .Columns(6).Width = 1000
        .Columns(6).Caption = "Jenis Tarif"
        .Columns(7).Width = 400
        .Columns(7).Caption = "Jumlah"
        .Columns(7).Alignment = dbgRight
        .Columns(8).Width = 1200
        .Columns(8).Caption = "Tarif"
        .Columns(8).Alignment = dbgRight
        .Columns(9).Width = 1200
        .Columns(9).Alignment = dbgRight
        .Columns(9).Caption = "Total Biaya"
        .Columns(10).Width = 2400
        .Columns(10).Caption = "Dokter"
        .Columns(11).Width = 2000
        .Columns(11).Caption = "Operator Batal Pelayanan"
        .Columns(12).Width = 1500 'KdPelayananRS
        .Columns(12).Caption = "Tanggal Batal"
        .Columns(13).Width = 1500
        .Columns(13).Caption = "Nama Kompter"
        .Columns(14).Width = 2500
        .Columns(14).Caption = "Keterangan"
        
'        .Columns(13).Width = 0 'KdRuangan
'        .Columns(14).Width = 2000
'        .Columns(15).Width = 2500

        .Columns(8).NumberFormat = "#,###"
        .Columns(9).NumberFormat = "#,###"
    End With
    
    strSQL = "SELECT count(nopendaftaran) from HistoryBatalPelayanan where nopendaftaran = '" & mstrNoPen & "'"
    Call msubRecFO(rs2, strSQL)
     txtjumlahhapus.Caption = rs2(0) & " Pelayanan Telah Dibatalkan"
  Exit Sub
Errload:
    msubPesanError
End Sub

Public Sub subLoadRiwayatDiagnosa(blnAll As Boolean)
    On Error GoTo hell
    Set rs = Nothing
    strSQL = ""
    If blnAll = False Then
        strSQL = "Select * from V_DaftarDiagnosaPasien where nocm = '" & mstrNoCM & "' AND NoPendaftaran = '" & mstrNoPen & "'"
    Else
        strSQL = "Select * from V_DaftarDiagnosaPasien where nocm = '" & mstrNoCM & "'"
    End If
    Call msubRecFO(rs, strSQL)
    Set dgRiwayatDiagnosa.DataSource = rs
    With dgRiwayatDiagnosa
        .Columns(0).Width = 1500 'NoPendaftaran
        .Columns(1).Width = 0 'NoCM
        .Columns(2).Width = 1590 'TglPeriksa
        .Columns(3).Width = 2000 'JenisDiagnosa
        .Columns(4).Width = 1100 'KdDiagnosa ICD 10
        .Columns(4).Caption = "Kode ICD 10"
        .Columns(5).Width = 2700 'Diagnosa ICD 10
        .Columns(5).Caption = "Diagnosa ICD 10"
        .Columns(6).Width = 2500 'JenisDiagnosa
        .Columns(6).Caption = "JenisDiagnosaTindakan"
        .Columns(7).Width = 1000 'KdDiagnosaTindakan ICD 9
        .Columns(7).Caption = "Kode ICD 9"
        .Columns(8).Width = 2700 'DiagnosaTindakan ICD 9
        .Columns(8).Caption = "Diagnosa Tindakan ICD 9"
        .Columns(9).Width = 2000 '[Ruang Periksa]
        .Columns(10).Width = 2700 '[Dokter Pemeriksa]
        .Columns(11).Width = 0 '[Nama Pasien]
        .Columns(12).Width = 0 'JK
        .Columns(13).Width = 0 'Umur
        .Columns(14).Width = 0 'KdJnsDiagnosa
        .Columns(15).Width = 0 'KdJnsDiagnosaTindakan
        .Columns(16).Width = 0 'IdDokterPemeriksa
    End With

    Set rs = Nothing
    Exit Sub
hell:
    Call msubPesanError
End Sub

'Untuk meload riwayat pemeriksaan yang sudah pernah didapat
Public Sub subLoadRiwayatPemeriksaan(blnAll As Boolean)
    On Error GoTo Errload
    If blnAll = False Then
        strSQL = "Select * from V_RiwayatPemeriksaanPasien where nocm = '" & mstrNoCM & "' AND KdRuangan='" & mstrKdRuangan & "'"
    Else
        strSQL = "Select * from V_RiwayatPemeriksaanPasien where nocm = '" & mstrNoCM & "'"
    End If
    msubRecFO rs, strSQL
    Set dgRiwayatPemeriksaan.DataSource = rs
    With dgRiwayatPemeriksaan
        .Columns(0).Width = 0 'nocm
        .Columns(1).Width = 0 ' nopendaftaran
        .Columns(2).Width = 2400
        .Columns(3).Width = 1590
        .Columns(4).Width = 4000
        .Columns(5).Width = 3000
        .Columns(6).Width = 2500
        .Columns("KdRuangan").Width = 0
        .Columns("NoLab_Rad").Width = 0
        .Columns("KdJnsPelayanan").Width = 0
        .Columns("KdPelayananRS").Width = 0
    End With
    Set rs = Nothing
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Untuk meload riwayat hasil pemeriksaan yang sudah pernah didapat
Public Sub subLoadRiwayatHasilPemeriksaan()
    On Error GoTo Errload
    strSQL = "Select NoLab_Rad, [Ruang Pemeriksa], [Dokter Pemeriksa], TglPendaftaran, TglHasil, [Asal Rujukan], [Ruangan Perujuk], [Dokter Perujuk], KdInstalasi from V_RiwayatHasilPemeriksaan where nocm = '" & mstrNoCM & "'"
    msubRecFO rs, strSQL
    Set dgHasilPemeriksaan.DataSource = rs
    dgHasilPemeriksaan.Columns("KdInstalasi").Width = 0
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Untuk meload pelayanan yang sudah pernah didapat
Public Sub subLoadPelayananDidapat(Optional ByVal filterBelumBayar As Boolean)
On Error GoTo Errload
'    Di edit krn semua transaksi yg berhubungan dengan pasien di munculkan
'    If Not filterBelumBayar Then
'        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
'        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
'        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
'        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat, IdDokter FROM V_BiayaPelayananTindakan WHERE " _
'        & "NoPendaftaran='" & mstrNoPen & "' And KdRuangan = '" & mstrKdRuangan & "' ORDER BY TglPelayanan desc"
     If Not filterBelumBayar Then
        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat, IdDokter FROM V_BiayaPelayananTindakan WHERE " _
        & "NoPendaftaran='" & mstrNoPen & "' ORDER BY TglPelayanan desc"
    Else
'    Di edit krn semua transaksi yg berhubungan dengan pasien di munculkan
'        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
'        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
'        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
'        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat, IdDokter FROM V_BiayaPelayananTindakan WHERE " _
'        & "NoPendaftaran='" & mstrNoPen & "' AND [Status Bayar] = 'Belum Dibayar' And KdRuangan = '" & mstrKdRuangan & "' ORDER BY TglPelayanan desc"
        
         strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat, IdDokter FROM V_BiayaPelayananTindakan WHERE " _
        & "NoPendaftaran='" & mstrNoPen & "' AND [Status Bayar] = 'Belum Dibayar' ORDER BY TglPelayanan desc"
    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgTindakan.DataSource = rs
    With dgTindakan
        .Columns(0).Width = 1600
        .Columns(1).Width = 2500
        .Columns(2).Width = 3000
        .Columns(3).Width = 1600
        .Columns(4).Width = 900
        .Columns(5).Width = 1000
        .Columns(6).Width = 500
        .Columns(7).Width = 400
        .Columns(7).Alignment = dbgRight
        .Columns(8).Width = 1200
        .Columns(8).Alignment = dbgRight
        .Columns(9).Width = 1200
        .Columns(9).Alignment = dbgRight
        .Columns(10).Width = 2400
        .Columns(11).Width = 1200
        .Columns(12).Width = 0 'KdPelayananRS
        .Columns(13).Width = 0 'KdRuangan
        .Columns(14).Width = 2000
        .Columns(15).Width = 8000

        .Columns(8).NumberFormat = "#,###"
        .Columns(9).NumberFormat = "#,###"
    End With

    If chkBelumBayar.Value = 0 Then
        strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPelayananTindakan " _
        & "WHERE NoPendaftaran='" _
        & mstrNoPen & "'"
    Else
        strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPelayananTindakan " _
        & "WHERE NoPendaftaran='" _
        & mstrNoPen & "' AND [Status Bayar]='Belum Dibayar'"
    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount <> 0 Then
        txtTindakanTotal.Text = FormatCurrency(rs.Fields(0).Value, 2)
    Else
        txtTindakanTotal.Text = FormatCurrency(0, 2)
    End If
    If txtAlkesTotal.Text = "" Then
        txtAlkesTotal.Text = 0
        txtAlkesTotal.Text = FormatCurrency(txtAlkesTotal.Text, 2)
    End If
    If FormatCurrency(rs.Fields(0).Value, 2) <> Null Then
        txtGrandTotal.Text = CCur(txtTindakanTotal.Text) + CCur(txtAlkesTotal)
        txtGrandTotal.Text = FormatCurrency(txtGrandTotal.Text, 2)
    Else
        txtGrandTotal.Text = (txtTindakanTotal.Text)
        txtGrandTotal.Text = txtGrandTotal.Text
    End If
    strSQL = "SELECT count(nopendaftaran) from HistoryBatalPelayanan where nopendaftaran = '" & mstrNoPen & "'"
    Call msubRecFO(rs2, strSQL)
     txtjumlahhapus.Caption = rs2(0) & " Pelayanan Telah Dibatalkan"
    Exit Sub
Errload:
    msubPesanError
End Sub

'Untuk meload pemakaian obat dan alkes yang sudah pernah didapat
Public Sub subPemakaianObatAlkes()
    On Error GoTo Errload
    Dim strTotalRetur As Currency
'    strSQL = "SELECT TglPelayanan,[Detail Jenis Brg],NamaBarang," _
'    & "NamaRuangan AS [Ruang Pelayanan],Kelas,JenisTarif,SatuanJml as Sat," _
'    & "JmlBarang as Jml,HargaSatuan as Tarif,BiayaTotal,DokterPemeriksa," _
'    & "[Status Bayar],KdBarang,KdAsal,Operator,KdRuangan,NoTerima,ResepKe " _
'    & "FROM V_BiayaPemakaianObatAlkes WHERE NoPendaftaran='" _
'    & mstrNoPen & "' ORDER BY TglPelayanan"

'    strSQL = "SELECT DISTINCT TglPelayanan,[Detail Jenis Brg],NamaBarang," _
'    & "NamaRuangan AS [Ruang Pelayanan],Kelas,JenisTarif,SatuanJml as Sat," _
'    & "JmlBarang as Jml,HargaSatuan as Tarif,BiayaAdministrasi ,BiayaTotal,DokterPemeriksa," _
'    & "[Status Bayar],KdBarang,KdAsal,Operator,KdRuangan,NoTerima,ResepKe,[Status Retur],NamaPelayanan " _
'    & "FROM V_BiayaPemakaianObatAlkesReturObatAlkesRawatInap WHERE NoPendaftaran='" _
'    & mstrNoPen & "' and JmlBarang<>0 ORDER BY TglPelayanan"
    strSQL = "SELECT DISTINCT TglPelayanan,[Detail Jenis Brg],NamaBarang," _
    & "NamaRuangan AS [Ruang Pelayanan],Kelas,JenisTarif,SatuanJml as Sat," _
    & "JmlBarang as Jml,HargaSatuan as Tarif,BiayaAdministrasi,TarifService,BiayaTotal,DokterPemeriksa," _
    & "[Status Bayar],KdBarang,KdAsal,Operator,KdRuangan,NoTerima,ResepKe,[Status Retur],NamaPelayanan " _
    & "FROM V_BiayaPemakaianObatAlkes WHERE NoPendaftaran='" _
    & mstrNoPen & "' ORDER BY TglPelayanan"
    
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgObatAlkes.DataSource = rs
    With dgObatAlkes
        .Columns(0).Width = 1600
        .Columns(1).Width = 2000
        .Columns(2).Width = 2000
        .Columns(3).Width = 1600
        .Columns(4).Width = 900
        .Columns(5).Width = 1000
        .Columns(6).Width = 400
        .Columns(7).Width = 400
        .Columns(7).Alignment = dbgRight
        .Columns(8).Width = 1200
        .Columns(8).Alignment = dbgRight
        .Columns(9).Width = 1200
        .Columns(9).Alignment = dbgRight
        .Columns(10).Width = 1200
        .Columns(11).Width = 1200
        .Columns(12).Width = 2400
        .Columns(13).Width = 1200
        .Columns(14).Width = 0
        .Columns(15).Width = 0
        .Columns(16).Width = 0
        .Columns(17).Width = 0
        .Columns("ResepKe").Width = 0
        .Columns("KdAsal").Width = 0
        .Columns("Noterima").Width = 0
        .Columns("Status Retur").Width = 0
        .Columns(20).Width = 2400
'        .Columns(21).Width = 2400

    End With

'    strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPemakaianObatAlkes " _
'    & "WHERE NoPendaftaran='" _
'    & mstrNoPen & "' and NamaPelayanan = '-'"
    strSQL = "SELECT SUM(BiayaTotal) AS BiayaTotal FROM V_BiayaPemakaianObatAlkes_New " _
    & "WHERE NoPendaftaran='" _
    & mstrNoPen & "' and NamaPelayanan = '-'"

    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount <> 0 Then
        txtAlkesTotal.Text = FormatCurrency(rs.Fields(0).Value, 2)
        If IsNull(rs.Fields(0)) = True Then txtAlkesTotal.Text = FormatCurrency(0, 2)
    Else
        txtAlkesTotal.Text = FormatCurrency(0, 2)
    End If
    If txtTindakanTotal.Text = "" Then
        txtTindakanTotal.Text = 0
        txtTindakanTotal.Text = FormatCurrency(txtTindakanTotal.Text, 2)
    End If
    
'    strSQL = "SELECT dbo.ReturnPemakaianAlkes.NoPendaftaran, SUM(dbo.PemakaianAlkes.HargaSatuan * dbo.ReturnPemakaianAlkes.JmlRetur) AS HargaSatuan " & _
'             "FROM dbo.ReturnPemakaianAlkes INNER JOIN " & _
'             "dbo.PemakaianAlkes ON dbo.ReturnPemakaianAlkes.NoPendaftaran = dbo.PemakaianAlkes.NoPendaftaran AND " & _
'             "dbo.ReturnPemakaianAlkes.KdBarang = dbo.PemakaianAlkes.KdBarang AND dbo.ReturnPemakaianAlkes.KdRuangan = dbo.PemakaianAlkes.KdRuangan AND " & _
'             "dbo.ReturnPemakaianAlkes.KdAsal = dbo.PemakaianAlkes.KdAsal And dbo.ReturnPemakaianAlkes.NoTerima = dbo.PemakaianAlkes.NoTerima " & _
'             "where dbo.ReturnPemakaianAlkes.NoPendaftaran = '" & mstrNoPen & "' GROUP BY dbo.ReturnPemakaianAlkes.NoPendaftaran "
'    Call msubRecFO(rsD, strSQL)
'    If rsD.EOF = False Then
'        strTotalRetur = rsD(1)
'    Else
'        strTotalRetur = 0
'    End If
    
    txtGrandTotal.Text = CCur(txtTindakanTotal.Text) + CCur(txtAlkesTotal) ' - CCur(strTotalRetur)
    txtGrandTotal.Text = FormatCurrency(txtGrandTotal.Text, 2)
    Exit Sub
Errload:
    Call msubPesanError

End Sub

Private Sub Form_Unload(Cancel As Integer)
    IsActive = False
    frmDaftarPasienRJ.Enabled = True
End Sub

Private Sub optBelumBayar_Click()
    If Me.chkBelumBayar Then
        subLoadPelayananDidapat True
        Call subPemakaianObatAlkes
    End If
End Sub

Private Sub optObat_Click()
On Error GoTo Errload
Dim tempKode As String
    mstrNoPen = txtNoPendaftaran.Text
    With frmOrderPelayananOA
'        .UseRacikan = False
        .Show
        .txtNoCMOA.Text = txtNoCM.Text
        .txtNoPendaftaranOA.Text = txtNoPendaftaran.Text
        .txtNamaForm.Text = Me.Name
        .txtNamaPasien.Text = txtNamaPasien.Text
        .txtSex.Text = txtSex.Text
'        If dgDaftarPasienRI.Columns(3).Value = "L" Then
'            .txtSex.Text = "Laki-Laki"
'        Else
'            .txtSex.Text = "Perempuan"
'        End If
        .txtThn.Text = txtThn.Text
        .txtBln.Text = txtBln.Text
        .txtHr.Text = txtHr.Text
'        mstrKdKelas = dgDaftarPasienRI.Columns("KdKelas").Value
'        mstrKdSubInstalasi = dgDaftarPasienRI.Columns("KdSubInstalasi").Value
'        mstrValid = dgDaftarPasienRI.Columns("NoPakai")
        .txtRP.Text = mstrNamaRuangan
    
    For i = 1 To .fgData.Rows - 1
        If .fgData.TextMatrix(i, 3) = "" Then
            .fgData.Row = i
            .fgData.Col = 1
            Call .fgData_KeyPress(110)
            .dcJenisObat.Text = "Non Racikan"
            Call .dcJenisObat_KeyPress(13)
        End If
    Next i
        
    End With
    
     strSQL = "SELECT dbo.RegistrasiRJ.IdDokter, dbo.DataPegawai.NamaLengkap " & _
    " FROM dbo.RegistrasiRJ INNER JOIN dbo.DataPegawai ON dbo.RegistrasiRJ.IdDokter = dbo.DataPegawai.IdPegawai " & _
    " WHERE (dbo.RegistrasiRJ.NoPendaftaran = '" & txtNoPendaftaran.Text & "')"
    Call msubRecFO(rs, strSQL)

    If Not rs.EOF Then
        tempKode = rs(0).Value
        frmOrderPelayananOA.txtDokter.Text = rs(1).Value
        mstrKdDokter = tempKode
        frmOrderPelayananOA.txtKdDokter.Text = tempKode
        mintJmlDokter = rs.RecordCount
'        frmOrderPelayananOA.chkDokterPemeriksa.Value = 1
        frmOrderPelayananOA.dgDokter.Visible = False
    Else
        mstrKdDokter = ""
        mintJmlDokter = 0
    End If
   
    strSQL = "SELECT KdKelompokPasien, IdPenjamin FROM V_KelasTanggunganPenjamin WHERE (NoPendaftaran = '" & mstrNoPen & "')"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
        mstrKdJenisPasien = rs("KdKelompokPasien").Value
        mstrKdPenjaminPasien = IIf(IsNull(rs("IdPenjamin")), "2222222222", rs("IdPenjamin"))
    End If
    
    Me.Enabled = False
    fraOrder.Visible = False
Exit Sub
Errload:
    Call msubPesanError

End Sub

Private Sub optSudahBayar_Click()
Set rs = Nothing
        strSQL = "SELECT TglPelayanan,JenisPelayanan,NamaPelayanan,NamaRuangan AS [Ruang Pelayanan]," _
        & "Kelas,JenisTarif,CITO,JmlPelayanan as Jml,Total as Tarif,BiayaTotal," _
        & "DokterPemeriksa,[Status Bayar],KdPelayananRS,KdRuangan,Operator," _
        & "dbo.getParamedisFromPelayanan(NoPendaftaran,KdRuangan,TglPelayanan,KdPelayananRS) as Perawat FROM V_BiayaPelayananTindakan WHERE " _
        & "NoPendaftaran='" & mstrNoPen & "' AND [Status Bayar] = 'Sudah Dibayar' ORDER BY TglPelayanan desc"
    
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgTindakan.DataSource = rs
    With dgTindakan
        .Columns(0).Width = 1600
        .Columns(1).Width = 2500
        .Columns(2).Width = 3000
        .Columns(3).Width = 1600
        .Columns(4).Width = 900
        .Columns(5).Width = 1000
        .Columns(6).Width = 500
        .Columns(7).Width = 400
        .Columns(7).Alignment = dbgRight
        .Columns(8).Width = 1200
        .Columns(8).Alignment = dbgRight
        .Columns(9).Width = 1200
        .Columns(9).Alignment = dbgRight
        .Columns(10).Width = 2400
        .Columns(11).Width = 1200
        .Columns(12).Width = 0 'KdPelayananRS
        .Columns(13).Width = 0 'KdRuangan
        .Columns(14).Width = 2000
        .Columns(15).Width = 8000

        .Columns(8).NumberFormat = "#,###"
        .Columns(9).NumberFormat = "#,###"
    End With

'    If chkBelumBayar.Value = 0 Then
'        strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPelayananTindakan " _
'        & "WHERE NoPendaftaran='" _
'        & mstrNoPen & "'"
'    Else
        strSQL = "SELECT sum(BiayaTotal) as TotalBayar FROM V_BiayaPelayananTindakan " _
        & "WHERE NoPendaftaran='" _
        & mstrNoPen & "' AND [Status Bayar]='Sudah Dibayar'"
'    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount <> 0 Then
        txtTindakanTotal.Text = FormatCurrency(rs.Fields(0).Value, 2)
    Else
        txtTindakanTotal.Text = FormatCurrency(0, 2)
    End If
    If txtAlkesTotal.Text = "" Then
        txtAlkesTotal.Text = 0
        txtAlkesTotal.Text = FormatCurrency(txtAlkesTotal.Text, 2)
    End If
    If FormatCurrency(rs.Fields(0).Value, 2) <> Null Then
        txtGrandTotal.Text = CCur(txtTindakanTotal.Text) + CCur(txtAlkesTotal)
        txtGrandTotal.Text = FormatCurrency(txtGrandTotal.Text, 2)
    Else
        txtGrandTotal.Text = (txtTindakanTotal.Text)
        txtGrandTotal.Text = txtGrandTotal.Text
    End If
    
    Exit Sub
Errload:
    msubPesanError

End Sub

Public Sub optTindakan_Click()
On Error GoTo Errload
'    If dgDaftarPasienRI.ApproxCount = 0 Then Exit Sub
    mstrNoPen = txtNoPendaftaran.Text
    With frmKonsul_OrderPelayanan
        .Show
        If .chkInternal.Value = Checked Then
            .txtNoCMTM.Text = txtNoCM.Text
            .txtNoPendaftaranTM.Text = txtNoPendaftaran.Text
        
            .txtNamaPasien.Text = txtNamaPasien.Text
            .txtSex.Text = txtSex.Text
'        If dgDaftarPasienRI.Columns(3).Value = "L" Then
'            .txtSex.Text = "Laki-Laki"
'        Else
'            .txtSex.Text = "Perempuan"
'        End If
            .txtThn.Text = txtThn.Text
            .txtBln.Text = txtBln.Text
            .txtHr.Text = txtHr.Text
            .dcDokterPerujuk.BoundText = mstrKdDokter
'        mstrKdKelas = dgDaftarPasienRI.Columns("KdKelas").Value
'        mstrKdSubInstalasi = dgDaftarPasienRI.Columns("KdSubInstalasi").Value
'        mstrValid = dgDaftarPasienRI.Columns("NoPakai")
            .txtNamaForm.Text = Me.Name
            .dcInstalasi.SetFocus
        Else
            .txtNoCMTMEksternal.Text = txtNoCM.Text
            .txtNoPendaftaranTMEksternal.Text = txtNoPendaftaran.Text
            .txtNamaPasienEksternal.Text = txtNamaPasien.Text
            .txtSexEksternal.Text = txtSex.Text
            .txtThnEksternal.Text = txtThn.Text
            .txtBlnEksternal.Text = txtBln.Text
            .txtHrEksternal.Text = txtHr.Text
        End If
    End With
    Me.Enabled = False
    fraOrder.Visible = False
Exit Sub
Errload:
    Call msubPesanError
End Sub


'Private Sub PictureECG_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
'    If Button = 1 Then
'
''        xpos = 0
''        ypos = PictureECG.Width
'
'        ' Change the cursor to hand grab icon
''        picBox.MouseIcon = LoadPicture(App.path & "\Resources\Cursors\grab.ico")
'    End If
'End Sub

'Private Sub PictureECG_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
'    If Button = 1 Then
'        ' Store the coordinates of the mouse cursor
'        xpos = 0
'        ypos = PictureECG.Width
'
'        ' Change the cursor to hand grab icon
''        picBox.MouseIcon = LoadPicture(App.path & "\Resources\Cursors\grab.ico")
'    End If
'End Sub

'Private Sub PictureECG_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
''    If isClick = True Then
''    Call Redrawgambar(X)
''    If (CurrentX = 0) Then
''        CurrentX = PictureECG.Width
''    End If
''
''   End If
''    HScroll1_Change
''    If (Text2.Text = "") Then Exit Sub
''    Text3.Text = X
''    Text1.Text = Text2.Text - Text3.Text
'     If Button = 1 Then
'        ' Drag the picture box around the form
'        PictureECG.Move X + (PictureECG.Left - xpos), Y + (PictureECG.Top - ypos)
'    End If
'End Sub

'Private Sub PictureECG_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'    CurrentX = X
'        isClick = False
'        Text2.Text = ""
'
'End Sub

Private Sub sstTP_Click(PreviousTab As Integer)
        Select Case sstTP.Tab
            Case 0 'pelayanan tindakan
                'Dim tab1 As String
                Call subLoadPelayananDidapat
            
                stab = (sstTP.Tab = 0)
                stab = 1
                
                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananTindakan')"
                Call msubRecFO(rs, strSQL)
                
                '--
                If rs.EOF = True Then
                    frmUsPassPelayananTindakan.Visible = True
                    
                    chkBelumBayar.Enabled = False
                    cmdUbahPT.Enabled = False
                    cmdHapusDataPT.Enabled = False
                    cmdTambahPT.Enabled = False
                    
                    Exit Sub
                  Else
                      frmUsPassPelayananTindakan.Visible = False
                    
                    chkBelumBayar.Enabled = True
                    cmdUbahPT.Enabled = True
                    cmdHapusDataPT.Enabled = True
                    cmdTambahPT.Enabled = True
                End If
                '--
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassPelayananTindakan.Visible = False
'                Else
'                    frmUsPassPelayananTindakan.Visible = True
'
'                    chkBelumBayar.Enabled = False
'                    cmdUbahPT.Enabled = False
'                    cmdHapusDataPT.Enabled = False
'                    cmdTambahPT.Enabled = False
'                End If
                
                
            Case 1 'pemakaian obat alkes
                'Dim tab2 As String
                Call subPemakaianObatAlkes
            
                stab = (sstTP.Tab = 1)
                stab = 2

                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananObatAlkes')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassOA.Visible = True
                    
                    chkAlergi.Enabled = False
                    cmdReturObat.Enabled = False
                    cmdRiwayatResep.Enabled = False
                    cmdHapusDataPOA.Enabled = False
                    cmdTambahPOA.Enabled = False
                    
                    Exit Sub
                Else
                    frmUsPassOA.Visible = False
                    
                    chkAlergi.Enabled = True
                    cmdReturObat.Enabled = True
                    cmdRiwayatResep.Enabled = True
                    cmdHapusDataPOA.Enabled = True
                    cmdTambahPOA.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassOA.Visible = False
'                Else
'                    frmUsPassOA.Visible = True
'
'                    chkAlergi.Enabled = False
'                    cmdReturObat.Enabled = False
'                    cmdRiwayatResep.Enabled = False
'                    cmdHapusDataPOA.Enabled = False
'                    cmdTambahPOA.Enabled = False
'                End If


            Case 2 'riwayat catatan klinis
                'Dim tab3 As String
                Call subLoadRiwayatCatatanKlinis


                
                stab = (sstTP.Tab = 2)
                stab = 3
                Call subLoadRiwayatCatatanKlinis
                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananCatatanKlinis')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatCK.Visible = True
                    
'                    cmdKehamilandanKB.Enabled = False
                    cmdUbahCatatanKlinis.Enabled = False
                    cmdHapusCatataKlinis.Enabled = False
                    cmdTambahCatatanKlinis.Enabled = False
                    
                    Exit Sub
                  Else
                    frmUsPassRiwayatCK.Visible = False
                    
'                    cmdKehamilandanKB.Enabled = True
                    cmdHapusCatataKlinis.Enabled = True
                    cmdHapusDataPOA.Enabled = True
                    cmdTambahCatatanKlinis.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatCK.Visible = False
'                Else
'                    frmUsPassRiwayatCK.Visible = True
'
'                    cmdKehamilandanKB.Enabled = False
'                    cmdHapusCatataKlinis.Enabled = False
'                    cmdHapusDataPOA.Enabled = False
'                    cmdTambahCatatanKlinis.Enabled = False
'                End If
                
                
            Case 3 'riwayat catatan medis
                'Dim tab4 As String
                Call subLoadRiwayatCatatanMedis
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 3)
                stab = 4

                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananCatatanMedis')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatCM.Visible = True
                    
                    cmdCetakCatatanMedis.Enabled = False
                    cmdUbahCatatanMedis.Enabled = False
                    cmdHapusCatatanMedis.Enabled = False
                    cmdTambahCatatanMedis.Enabled = False
                    
                    Exit Sub
                Else
                    frmUsPassRiwayatCM.Visible = False
                    
                    cmdCetakCatatanMedis.Enabled = True
                    cmdUbahCatatanMedis.Enabled = True
                    cmdHapusCatatanMedis.Enabled = True
                    cmdTambahCatatanMedis.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatCM.Visible = False
'                Else
'                    frmUsPassRiwayatCM.Visible = True
'
'                    cmdCetakCatatanMedis.Enabled = False
'                    cmdUbahCatatanMedis.Enabled = False
'                    cmdHapusCatatanMedis.Enabled = False
'                    cmdTambahCatatanMedis.Enabled = False
'                End If
                
                
            Case 4 'riwayat diagnosa
                'Dim tab5 As String
                Call subLoadRiwayatDiagnosa(False)
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 4)
                stab = 5

                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananDiagnosa')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatDiagnosa.Visible = True
                    
                    chkTampil.Enabled = False
                    cmdCetakDiagnosa.Enabled = False
                    cmdICD9.Enabled = False
                    cmdDelDiagnosa.Enabled = False
                    cmdTambahDiagnosa.Enabled = False
                    
                    Exit Sub
                Else
                    frmUsPassRiwayatDiagnosa.Visible = False
                    
                    chkTampil.Enabled = True
                    cmdCetakDiagnosa.Enabled = True
                    cmdICD9.Enabled = True
                    cmdDelDiagnosa.Enabled = True
                    cmdTambahDiagnosa.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatDiagnosa.Visible = False
'                Else
'                    frmUsPassRiwayatDiagnosa.Visible = True
'
'                    chkTampil.Enabled = False
'                    cmdCetakDiagnosa.Enabled = False
'                    cmdICD9.Enabled = False
'                    cmdDelDiagnosa.Enabled = False
'                    cmdTambahDiagnosa.Enabled = False
'                End If
                
                
            Case 5 'riwayat catatan operasi
                'Dim stab As String
                Call subLoadRiwayatOperasi
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 6)
                stab = 6

                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananTindakanMedis')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatTM.Visible = True
                    
                    cmdHapusTM.Enabled = False
                    cmdTambahTM.Enabled = False
                    
                    Exit Sub
                Else
                    frmUsPassRiwayatTM.Visible = False
                    
                    cmdHapusTM.Enabled = True
                    cmdTambahTM.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatTM.Visible = False
'                Else
'                    frmUsPassRiwayatTM.Visible = True
'
'                    cmdHapusTM.Enabled = False
'                    cmdTambahTM.Enabled = False
'                End If
                
                
            Case 6 'riwayat konsul
                'Dim tab7 As String
                Call subLoadRiwayatKonsul
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 6)
                stab = 7
'                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul='" & stab & "'"
                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananKonsul')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatKonsul.Visible = True
                    
                    cmdHapusKonsul.Enabled = False
                    cmdTambahKonsul.Enabled = False
                    
                    Exit Sub
                Else
                    frmUsPassRiwayatKonsul.Visible = False
                    cmdHapusKonsul.Enabled = True
                    cmdTambahKonsul.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatKonsul.Visible = False
'                Else
'                    frmUsPassRiwayatKonsul.Visible = True
'
'                    cmdHapusKonsul.Enabled = False
'                    cmdTambahKonsul.Enabled = False
'                End If
                
                
            Case 7 'riwayat kecelakaan
                'Dim tab8 As String
                Call subLoadRiwayatKecelakaan
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 7)
                stab = 8

                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananKecelakaan')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatKecelakaan.Visible = True
                    
                    Exit Sub
                 Else
                    frmUsPassRiwayatKecelakaan.Visible = False
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatKecelakaan.Visible = False
'                Else
'                    frmUsPassRiwayatKecelakaan.Visible = True
'                End If
                
                
            Case 8 'riwayat pemeriksaan
                'Dim tab9 As String
                Call subLoadRiwayatPemeriksaan(True)  'False
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 8)
                stab = 9

                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananRiwayatPemeriksaan')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatPemeriksaan.Visible = True
                    
                    cmdCetakRP.Enabled = False
                    
                    Exit Sub
                 Else
                    frmUsPassRiwayatPemeriksaan.Visible = False
                    
                    cmdCetakRP.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatPemeriksaan.Visible = False
'                Else
'                    frmUsPassRiwayatPemeriksaan.Visible = True
'
'                    cmdCetakRP.Enabled = False
'                End If
                
                
            Case 9 ' riwayat hasil pemeriksaan
                'Dim tab10 As String
                Call subLoadRiwayatHasilPemeriksaan
                'menyembunyikan periode tab

                
                stab = (sstTP.Tab = 9)
                stab = 10
                If dgHasilPemeriksaan.ApproxCount = 0 Then Exit Sub
                If dgHasilPemeriksaan.ApproxCount <> 0 Then
                    If dgHasilPemeriksaan.Columns("Ruang Pemeriksa") = "Radiologi" Then
                        strSQL = "select value from settingglobal where prefix='ViewHasilInPacs'"
                        Call msubRecFO(rs, strSQL)
                        If (rs.EOF = False) Then
                            If (rs(0).Value = "Y") Then
                                cmdHasilRad.Enabled = True
                                cmdCetakHasilPemeriksaan.Enabled = False
                            Else
                                cmdHasilRad.Enabled = False
                                cmdCetakHasilPemeriksaan.Enabled = True
                            End If
                        End If
                    Else
                        cmdCetakHasilPemeriksaan.Enabled = True
                    End If
                Else
                    cmdCetakHasilPemeriksaan.Enabled = True
                End If
                
                strSQL = "select KdObjectModul from V_OtorisasiUserPelayanan where IdPegawai='" & strIDPegawai & "' And KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananHasilPemeriksaan')"
                Call msubRecFO(rs, strSQL)
                
                If rs.EOF = True Then
                    frmUsPassRiwayatHasilPenunjang.Visible = True
                    
                    cmdCetakResume.Enabled = False
                    cmdCetakHasilPemeriksaan.Enabled = False
                    Exit Sub
                Else
                    frmUsPassRiwayatHasilPenunjang.Visible = False
                    
                    cmdCetakResume.Enabled = True
                    cmdCetakHasilPemeriksaan.Enabled = True
                End If
                
'                If stab = rs("KdObjectModul").Value Then
'                    frmUsPassRiwayatHasilPenunjang.Visible = False
'                Else
'                    frmUsPassRiwayatHasilPenunjang.Visible = True
'
'                    cmdCetakResume.Enabled = False
'                    cmdCetakHasilPemeriksaan.Enabled = False
'                End If
            Case 13
                strNoLab = ""
                strTanggal = ""
                Call loadHasilPeriksa
        End Select
End Sub

Private Sub sstTP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Select Case sstTP.Tab
            Case 0 'pelayanan tindakan
                dgTindakan.SetFocus
            Case 1 'pemakaian obat alkes
                dgObatAlkes.SetFocus
            Case 2 'riwayat catatan klinis
                dgCatatanKlinis.SetFocus
            Case 3 'riwayat catatan medis
                dgCatatanMedis.SetFocus
            Case 4 'riwayat diagnosa
                dgRiwayatDiagnosa.SetFocus
            Case 5 'riwayat catatan operasi
                dgRiwayatOperasi.SetFocus
            Case 6 'riwayat konsul
                dgKonsul.SetFocus
            Case 7 'riwayat kecelakaan
                dgKecelakaan.SetFocus
            Case 8 'riwayat pemeriksaan
                dgRiwayatPemeriksaan.SetFocus
            Case 9 ' riwayat hasil pemeriksaan
                dgHasilPemeriksaan.SetFocus
        End Select
    End If
End Sub

'Private Sub Text1_Change()
'HScroll1.Visible = True
'    If (Text1.Text = "" Or Text1.Text < 0) Then Exit Sub
'    HScroll1.Value = Text1.Text
'    Call cmdAssign_Click
'End Sub

Private Sub txtDokter_Change()
    If boolMatikanEventChange = True Then Exit Sub
    
    strFilterDokter = "WHERE NamaDokter like '%" & txtDokter.Text & "%'"
    
    mstrKdDokter = ""
    Call subLoadDokter
End Sub

Private Sub txtLanjutkanOA_Click()
Dim sqlTemp As String
Dim tmpID As String
Dim strQuery As String
Dim adoCommand As New ADODB.Command

Set rs = Nothing
sqlTemp = "select IdPegawai From Login where cast(Username as varchar) like '" & txtUserPemakaianOA.Text & "'"
rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
If rs.RecordCount = 0 Then
    MsgBox " Username dan Password anda salah ", vbCritical, "Peringatan"
    txtUserPemakaianOA.Text = ""
    txtPassPelayananOA.Text = ""
    txtUserPemakaianOA.SetFocus
    Exit Sub
End If
    
tmpID = rs(0)
Set rs = Nothing
    strUser = txtUserPemakaianOA.Text
    strPassEn = txtPassPelayananOA.Text
    strPassEn = Crypt(txtPassPelayananOA)

    Set rs = Nothing
    sqlTemp = "SELECT IdPegawai, cast(Username as varchar)as Username , cast(Password as varchar)as Password, Status, KdKategoryUser from Login where IdPegawai='" & tmpID & "'"
   
    rs.Open sqlTemp, dbConn, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        If UCase(txtUserPemakaianOA.Text) = UCase(rs!UserName) And txtPassPelayananOA.Text = Crypt(rs!Password) Then
                                                 
            strQuery = "SELECT KdKategoryUser FROM V_OtorisasiUserPelayanan WHERE idPegawai='" & tmpID & "' and KdKategoryUser ='" & subKdKategoryUser & "' and KdObjectModul in (select Value from SettingGlobal where Prefix='KdObjectPelayananObatAlkes')"
            Set rs = Nothing
            rs.Open strQuery, dbConn, adOpenDynamic, adLockOptimistic
                                                 
            'If rs(0).value = "01" Or rs(0).value = "10" Then
             If rs.EOF = False Then
                frmUsPassOA.Visible = False
                
                chkAlergi.Enabled = True
                cmdReturObat.Enabled = True
                cmdRiwayatResep.Enabled = True
                cmdHapusDataPOA.Enabled = True
                cmdTambahPOA.Enabled = True
                
                txtUserPemakaianOA.Text = ""
                txtPassPelayananOA.Text = ""
                
            Else
                MsgBox "Anda Harus Memiliki Hak akses Admin untuk Membuka Menu ini ", vbInformation, "Informasi"
                txtUserPemakaianOA.Text = ""
                txtPassPelayananOA.Text = ""
                txtUserPemakaianOA.SetFocus
            End If
          
        Else
            MsgBox "Password atau username salah", vbInformation, "Informasi"
            txtUserPemakaianOA.Text = ""
            txtPassPelayananOA.Text = ""
            txtUserPemakaianOA.SetFocus
        End If
    
    Else
        MsgBox "Maaf anda tidak berhak " & Chr(13) & "Membuka aplikasi ini", vbInformation, "Informasi"
        txtUserPemakaianOA.Text = ""
        txtPassPelayananOA.Text = ""
        txtUserPemakaianOA.SetFocus
    End If
End Sub

Private Sub txtNoPendaftaran_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then sstTP.SetFocus: sstTP.Tab = 0
End Sub

'untuk meload data dokter di grid
Private Sub subLoadDokter()
    On Error Resume Next
    strSQL = "SELECT KodeDokter AS [Kode Dokter],NamaDokter AS [Nama Dokter],JK,Jabatan FROM V_DaftarDokter " & strFilterDokter
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    intJmlDokter = rs.RecordCount
    Set dgDokter.DataSource = rs
    With dgDokter
        .Columns(0).Width = 1200
        .Columns(1).Width = 3500
        .Columns(2).Width = 400
        .Columns(3).Width = 3000
    End With
End Sub

'Store procedure untuk menghapus diagnosa
Private Sub sp_DelDiagnosa(ByVal adoCommand As ADODB.Command)
    Dim rsNew As New ADODB.recordset
    With adoCommand
        strSQL = "SELECT * FROM PeriksaDiagnosa WHERE NoPendaftaran='" & txtNoPendaftaran.Text & "' AND KdRuangan='" & mstrKdRuangan & "' AND KdDiagnosa='" & dgRiwayatDiagnosa.Columns("Kode ICD 10").Value & "' AND TglPeriksa='" & Format(dgRiwayatDiagnosa.Columns("TglPeriksa").Value, "yyyy/MM/dd HH:mm:ss") & "'"
        Set rsNew = Nothing
        rsNew.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly

        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdDiagnosa", adVarChar, adParamInput, 7, dgRiwayatDiagnosa.Columns("Kode ICD 10").Value)
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dgRiwayatDiagnosa.Columns("TglPeriksa").Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, rsNew("KdSubInstalasi").Value)
        .Parameters.Append .CreateParameter("StatusKasus", adChar, adParamInput, 4, rsNew("StatusKasus").Value)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_Diagnosa"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penghapusan Diagnosa Pasien", vbCritical, "Validasi"
        Else
            '            MsgBox "Pemasukan Biaya Pelayanan Pasien sukses", vbExclamation, "Validasi"
            Call Add_HistoryLoginActivity("Delete_Diagnosa")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

'Untuk meload riwayat catatan klinis yang sudah pernah didapat
Public Sub subLoadRiwayatCatatanKlinis()
    On Error GoTo Errload
    strSQL = "SELECT * " & _
    " FROM V_RiwayatCatatanKlinisPasien" & _
    " WHERE (nocm = '" & mstrNoCM & "')"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = True Then
    
    End If
    
    
    strSQL10 = "select Value from SettingGlobal where Prefix = 'KdRuanganKebidanan' "
    Call msubRecFO(rsB, strSQL10)
    If rsB.EOF = False Then
        If rsB.EOF = False Then
            If rsB("Value") = mstrKdRuangan Then
                cmdKehamilandanKB.Visible = True
            Else
                cmdKehamilandanKB.Visible = False
            End If
        End If
'    strSQL10 = "select Distinct JK from V_DaftarPasienAll where NoPendaftaran = '" & mstrNoPen & "' and KdRuangan = '" & mstrKdRuangan & "' "
'    Call msubRecFO(rsB, strSQL10)
'    If rsB.EOF = False Then
'        If rsB(0) = "L" Then
'
'            cmdKehamilandanKB.Enabled = False
'        Else
'            If mblnAdmin = False Then
'                cmdKehamilandanKB.Enabled = False
'            Else
'                cmdKehamilandanKB.Enabled = True
'            End If
'        End If
'    Else
'    If frmDaftarPasienRJ.dgDaftarPasienRJ.Columns(3) = "L" Then

    Set dgCatatanKlinis.DataSource = rs
    With dgCatatanKlinis
        .Columns(0).Width = 0 'NoCM
        .Columns(1).Width = 0 'NoPendaftaran
        .Columns(2).Width = 1590 'TglPeriksa
        .Columns(3).Width = 1500 '[Ruang Pemeriksaan]
        .Columns(4).Width = 1300 'TekananDarah
        .Columns(5).Width = 1000 'Nadi
        .Columns(6).Width = 1000 'Pernapasan
        .Columns(7).Width = 1000 'Suhu
        .Columns(8).Width = 1500 'BeratTinggiBadan
        .Columns(9).Width = 1500 'Kesadaran
        .Columns(10).Width = 1500 'Keterangan
        .Columns(11).Width = 1500 'Pemeriksa
        .Columns(12).Width = 0 'KdRuangan
        .Columns(13).Width = 0 'IdParamedis
        .Columns(14).Width = 0 'idPegawai
        .Columns(15).Width = 0
        .Columns(16).Width = 0
        .Columns(17).Width = 0
        
    End With
    End If
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Untuk meload riwayat catatan medis yang sudah pernah didapat
Public Sub subLoadRiwayatCatatanMedis()
    On Error GoTo Errload
'    strSQL = "SELECT *" & _
'        " FROM V_RiwayatCatatanMedisPasien " & _
'        " WHERE (nocm = '" & mstrNoCM & "')"
'    Call msubRecFO(rs, strSQL)

    strSQL = "SELECT *" & _
        " FROM V_RiwayatCatatanMedisPasien_N " & _
        " WHERE (nocm = '" & mstrNoCM & "')"
    Call msubRecFO(rs, strSQL)

    Set dgCatatanMedis.DataSource = rs
    With dgCatatanMedis
        .Columns(0).Width = 0 'NoCM
        .Columns(1).Width = 0 'NoPendaftaran
        .Columns(2).Width = 1590 'TglPeriksa
        .Columns(3).Width = 1500 'RuangPemeriksaan
        .Columns(4).Width = 1500 'KeluhanUtama
        '.Columns(5).Width = 2500 'Diagnosa
        .Columns(5).Width = 2500 'Pengobatan
        .Columns(6).Width = 1500 'Keterangan
        .Columns(7).Width = 2500 '[Dokter Pemeriksa]
        .Columns(8).Width = 0 'KdRuangan
        .Columns(9).Width = 1500 'alergi
        .Columns(10).Width = 0 'kdalergi
        .Columns(11).Width = 1500 'Triase
        .Columns(12).Width = 1500 'Imunisasi
        .Columns(13).Width = 0 'kdalergi
        .Columns(14).Width = 0 'kdimunisasi
        .Columns(15).Width = 0 'IdDokter
        .Columns(16).Width = 2000 'CatatanMedikKeluarga
    End With

    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Untuk meload riwayat Kecelakaan yang sudah pernah didapat
Public Sub subLoadRiwayatKecelakaan()
    On Error GoTo Errload
    strSQL = "SELECT *" & _
    " FROM V_RiwayatKecelakanPasien " & _
    " WHERE (nocm = '" & mstrNoCM & "')"
    Call msubRecFO(rs, strSQL)

    Set dgKecelakaan.DataSource = rs
    With dgKecelakaan
        .Columns(0).Width = 0 'NoCM
        .Columns(1).Width = 0 'NoPendaftaran
        .Columns(2).Width = 1590 'TglPeriksa
        .Columns(3).Width = 1500 '[Ruangan Pemeriksa]
        .Columns(4).Width = 2500 '[Kasus Kecelakaan]
        .Columns(5).Width = 1590  'TglKecelakaan
        .Columns(6).Width = 2500 'TempatKecelakaan
        .Columns(7).Width = 1500 'Pemeriksa
        .Columns(8).Width = 0 'KdRuangan
    End With
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Untuk meload riwayat konsul pasien
Public Sub subLoadRiwayatKonsul()
    On Error GoTo Errload
'    strSQL = "SELECT * " & _
'    " FROM V_RiwayatRujukanPasien " & _
'    " where (nocm = '" & mstrNoCM & "')"

'    strSQL = "SELECT * " & _
'    " FROM V_RiwayatRujukanPasienNew " & _
'    " where (NoPendaftaran = '" & mstrNoPen & "')"
    strSQL = "SELECT distinct * " & _
    " FROM V_RiwayatRujukanPasien_2" & _
    " where (NoPendaftaran = '" & mstrNoPen & "') "

    Call msubRecFO(rs, strSQL)

    Set dgKonsul.DataSource = rs
    With dgKonsul
        .Columns(0).Width = 0 'NoCM
        .Columns(1).Width = 0 'NoPendaftaran
        .Columns(2).Width = 1590 'TglDirujuk
        .Columns(3).Width = 2500 '[Ruangan Perujuk]
        .Columns(4).Width = 2500 '[Ruangan Tujuan]
        .Columns(5).Width = 2500 '[Dokter Perujuk]
        .Columns(6).Width = 1700 'StatusPeriksa
        .Columns(7).Width = 0 'KdRuanganAsal
        .Columns("KdRuanganTujuan").Width = 0 'KdRuanganTujuan
        .Columns("NoOrder").Width = 1500 'NoOrder
    End With
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Untuk meload riwayat operasi yang sudah pernah didapat
Public Sub subLoadRiwayatOperasi()
    On Error GoTo Errload
    strSQL = " SELECT     TOP (200) NoHasilPeriksa, NoCM as [No. Rekam Medis], NoPendaftaran, KasusPenyakit, JenisTindakanMedis, TglMulaiPeriksa, TglAkhirPeriksa, TglHasilPeriksa" & _
    " FROM   V_HasilTindakanMedis " & _
    " WHERE (nocm = '" & mstrNoCM & "')"
    Call msubRecFO(rs, strSQL)
    Set dgRiwayatOperasi.DataSource = rs
    With dgRiwayatOperasi
        .Columns(0).Width = 1200 'NoHasilPeriksa
        .Columns(1).Width = 1500 'NoCM
        .Columns(2).Width = 1000 'NoPendaftaran
        .Columns(3).Width = 2500 'kasusu penyakt
        .Columns(4).Width = 2000 'jenis tindakan medis
        .Columns(5).Width = 2000 'tgl mulai
        .Columns(6).Width = 2000 'tgl akhir
        .Columns(7).Width = 1900 'tgl hasil

    End With
    Exit Sub
Errload:
    Call msubPesanError
End Sub

'Store procedure untuk menghapus catatan klinis
Private Sub sp_DelBiayaCatatanKlinis(ByVal adoCommand As ADODB.Command)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dgCatatanKlinis.Columns("TglPeriksa").Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_CatatanKlinis"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam penghapusan catatan klinis", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Delete_CatatanKlinis")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

'Store procedure untuk menghapus catatan medis
Private Sub sp_DelBiayaCatatanMedis(ByVal adoCommand As ADODB.Command)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglPeriksa", adDate, adParamInput, , Format(dgCatatanMedis.Columns("TglPeriksa").Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_CatatanMedis"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam penghapusan catatan medis", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Delete_CatatanMedis")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

'Store procedure untuk menghapus data kecelakaan
Private Sub sp_DelKecelakaan(ByVal adoCommand As ADODB.Command)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_KasusKecelakaan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam penghapusan data kecelakaan", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Delete_KasusKecelakaan")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

'Store procedure untuk menghapus data konsul
Private Sub sp_DelKonsul(ByVal adoCommand As ADODB.Command)
On Error GoTo errSpDelKonsul
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglDirujuk", adDate, adParamInput, , Format(dgKonsul.Columns("TglDirujuk").Value, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Delete_PasienRujukan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam penghapusan data konsul", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Delete_PasienRujukan")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
errSpDelKonsul:
    Call msubPesanError
End Sub

Private Function sp_EditQtyBarang(f_KdBarang As String, f_KdAsal As String, f_Satuan As String, _
    f_JmlBarangLama As Integer, f_JmlBarangTambahan As Integer, _
    f_tglPelayanan As Date, f_KdJenisObat As String, f_ResepKe As Integer, f_NoTerima As String) As Boolean
    On Error GoTo Errload
    sp_EditQtyBarang = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, f_KdBarang)
        .Parameters.Append .CreateParameter("KdAsal", adChar, adParamInput, 2, f_KdAsal)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("Satuan", adChar, adParamInput, 1, f_Satuan)
        .Parameters.Append .CreateParameter("JmlBrgLama", adInteger, adParamInput, , f_JmlBarangLama)
        .Parameters.Append .CreateParameter("JmlBrgTambahan", adInteger, adParamInput, , f_JmlBarangTambahan)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(f_tglPelayanan, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdJenisObat", adChar, adParamInput, 2, f_KdJenisObat)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("ResepKe", adTinyInt, adParamInput, , f_ResepKe)
        .Parameters.Append .CreateParameter("NoTerima", adVarChar, adParamInput, 10, f_NoTerima)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Update_PemakaianObatAlkes"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data", vbCritical, "Validasi"
            sp_EditQtyBarang = False
        Else
            Call Add_HistoryLoginActivity("Update_PemakaianObatAlkes")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    Exit Function
Errload:
    sp_EditQtyBarang = False
    Call msubPesanError
End Function

Private Sub cmdEditData_Click()
    On Error GoTo Errload
    If dgObatAlkes.ApproxCount = 0 Then Exit Sub

    picEditQuanttyBarang.Left = (Me.Width - picEditQuanttyBarang.Width) / 2
    picEditQuanttyBarang.Top = (Me.Height - picEditQuanttyBarang.Height) / 4

    picEditQuanttyBarang.Visible = True
    txtKdBarangEdit.Text = ""
    txtKdAsalEdit.Text = ""

    txtKdBarangEdit.Text = dgObatAlkes.Columns("KdBarang")
    txtKdAsalEdit.Text = dgObatAlkes.Columns("KdAsal")
    txtNamaBarangEdit.Text = dgObatAlkes.Columns("NamaBarang")
    txtJmlBarangEditAwal.Text = dgObatAlkes.Columns("Jml")
    txtNoTerima.Text = dgObatAlkes.Columns("NoTerima")

    With txtJmlBarangEditBaru
        .Text = 1
        .SetFocus
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub cmdSimpanEditBarang_Click()
On Error GoTo Errload
Dim rsR As New recordset
Dim namaRuangan As String
    Dim strSqlR As String

    If Val(txtJmlBarangEditBaru.Text) = 0 Then
        txtJmlBarangEditBaru.SetFocus: txtJmlBarangEditBaru.SelStart = 0: txtJmlBarangEditBaru.SelLength = Len(txtJmlBarangEditBaru.Text)
        Exit Sub
    End If
'    strSQL = "SELECT JmlStok FROM StokRuangan WHERE (KdRuangan = '" & mstrKdRuangan & "') AND (KdBarang = '" & txtKdBarangEdit.Text & "') AND (KdAsal = '" & txtKdAsalEdit.Text & "')"
'    Call msubRecFO(rs, strSQL)
    
    If bolStatusFIFO = False Then
         strSQL = "SELECT JmlStok FROM StokRuangan WHERE (KdRuangan = '" & mstrKdRuangan & "') AND (KdBarang = '" & txtKdBarangEdit.Text & "') AND (KdAsal = '" & txtKdAsalEdit.Text & "')"
       Else
         strSQL = "SELECT JmlStok FROM StokRuanganfIFO WHERE (KdRuangan = '" & mstrKdRuangan & "') AND (KdBarang = '" & txtKdBarangEdit.Text & "') AND (KdAsal = '" & txtKdAsalEdit.Text & "')AND (Noterima = '" & txtNoTerima.Text & "')"
    End If
    Call msubRecFO(rs, strSQL)
        
    If Not rs.EOF Then
        If rs(0).Value < Val(txtJmlBarangEditBaru.Text) Then
            MsgBox "Jumlah Barang melebihi stok, stok barang (" & rs(0).Value & ")", vbExclamation, "Validasi"
            txtJmlBarangEditBaru.Text = rs(0).Value: txtJmlBarangEditBaru.SetFocus: txtJmlBarangEditBaru.SelStart = 0: txtJmlBarangEditBaru.SelLength = Len(txtJmlBarangEditBaru.Text)
            Exit Sub
        End If
        
        strSQL = "SELECT KdJenisObat, ResepKe" & _
        " From PemakaianAlkes " & _
        " Where (NoPendaftaran = '" & txtNoPendaftaran.Text & "' ) And (KdRuangan = '" & mstrKdRuangan & "') And (KdBarang = '" & txtKdBarangEdit.Text & "' ) And (KdAsal = '" & txtKdAsalEdit.Text & "') And (TglPelayanan = '" & Format(dgObatAlkes.Columns("TglPelayanan"), "yyyy/MM/dd HH:mm:ss") & "') And (SatuanJml = '" & dgObatAlkes.Columns("Sat") & "')"
        Call msubRecFO(rs, strSQL)
            
        If rs(0).Value = Null Then Exit Sub
        If rs.EOF = True Then Exit Sub
 
        If sp_EditQtyBarang(txtKdBarangEdit.Text, txtKdAsalEdit.Text, dgObatAlkes.Columns("Sat"), _
            Val(txtJmlBarangEditAwal.Text), Val(txtJmlBarangEditBaru.Text), _
            dgObatAlkes.Columns("TglPelayanan"), rs(0), rs(1), txtNoTerima.Text) = False Then Exit Sub

            picEditQuanttyBarang.Visible = False
            Call subPemakaianObatAlkes
            dgObatAlkes.SetFocus
'    Else
'        MsgBox "Barang atau asalBarang dari ruangan '" & NamaRuangan & "' habis ", vbExclamation, "Validasi"
     
    End If
Exit Sub
Errload:
        Call msubPesanError

End Sub

Private Sub txtJmlBarangEditBaru_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdSimpanEditBarang.SetFocus
'    If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack) Then KeyAscii = 0
'    If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeyEscape Or KeyAscii = Asc("+") Or KeyAscii = Asc("-")) Then Exit Sub
'    If Not (KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ Or KeyAscii = 32 Or KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeySpace Or KeyAscii = Asc(".")) Then Exit Sub
    Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtJmlBarangEditBaru_LostFocus()
    On Error GoTo Errload
    txtJmlBarangEditBaru.Text = Val(txtJmlBarangEditBaru.Text)
    If Val(txtJmlBarangEditBaru.Text) <> 0 Then
        txtJmlBarangEditBaru.Text = Format(txtJmlBarangEditBaru.Text, "#,###")
    End If
    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub subLoadDiagramOdonto()
    On Error GoTo hell
    Dim blnSudahAda As Boolean
    Dim strTglPeriksa As String
    Dim i As Integer

    If dgHasilPemeriksaan.ApproxCount = 0 Then Exit Sub

    strSQL = "select NoPendaftaran,TglPeriksa from DetailCatatanOdonto where NoPendaftaran='" & mstrNoPen & "'"
    Call msubRecFO(rs, strSQL)

    With frmDiagramOdonto
        .Show

        For i = 0 To 14
            .optAksi(i).Visible = False
        Next i
        .txtketerangan.Visible = False
        .Label3.Visible = False
        .lblBelumErupsi.Visible = False
        .lblErupsiSebagian.Visible = False
        .lblAnomaliBentuk.Visible = False
        .lblCalculus.Visible = False
        .picKaries.Visible = False
        .picNonVital.Visible = False
        .picTLogam.Visible = False
        .picTNonLogam.Visible = False
        .picMLogam.Visible = False
        .picMNonLogam.Visible = False
        .picSisaAkar.Visible = False
        .picGigiHilang.Visible = False
        .picJembatan.Visible = False
        .picGigiTiruanLepas.Visible = False
        .cmdSimpan.Visible = False
        .dtpTglPeriksa.Enabled = False

        .Frame2.Height = 800
        .Frame4.Top = .Frame2.Top + .Frame2.Height
        .Height = 8300

        .txtNoPendaftaran.Text = mstrNoPen
        .txtNoCM.Text = mstrNoCM
        .txtNamaPasien.Text = txtNamaPasien.Text
        If txtSex.Text = "L" Then
            .txtSex.Text = "Laki-Laki"
        Else
            .txtSex.Text = "Perempuan"
        End If
        .txtThn.Text = txtThn.Text
        .txtBln.Text = txtBln.Text
        .txtHr.Text = txtHr.Text
        .txtKls.Text = txtKls.Text
        .txtJenisPasien.Text = txtJenisPasien.Text
        .txtTglDaftar.Text = dgHasilPemeriksaan.Columns("TglHasil")

        strSQL = "SELECT KdKelompokPasien, IdPenjamin FROM V_KelasTanggunganPenjamin WHERE (NoPendaftaran = '" & mstrNoPen & "')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
            mstrKdJenisPasien = rs("KdKelompokPasien").Value
            mstrKdPenjaminPasien = IIf(IsNull(rs("IdPenjamin")), "2222222222", rs("IdPenjamin"))
        End If
        .subLoadDetailCatatanOdonto
    End With
    Exit Sub
hell:
    Call msubPesanError
End Sub

Public Sub subLoadDataRiwayatAlergiPasien()
    On Error GoTo Errload

    strSQL = "SELECT *" & _
        " FROM V_RiwayatCatatanAlergipasien " & _
        " WHERE NoCM = '" & txtNoCM.Text & "'"
    Call msubRecFO(rs, strSQL)

    Set dgAlergi.DataSource = rs
    With dgAlergi
        .Columns(0).Width = 1500 'NoCM
        .Columns(0).Caption = "No. Rekam Medis"
        .Columns(1).Width = 2000 'NoPendaftaran
        .Columns(2).Width = 0 'NamaPasien
        .Columns(3).Width = 2000 'TglPemeriksaan
        .Columns(4).Width = 2200 'RuanganPemeriksaan
        .Columns(5).Width = 0 'KdRuangan
        .Columns(6).Width = 3250 'NamaAlergi
        .Columns(7).Width = 2550 'NamaAlergi
    End With
    
 Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub txtPassCM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatCM.SetFocus
End Sub

Private Sub txtPassPelayananOA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtLanjutkanOA.SetFocus
End Sub

Private Sub txtPassRiwayatCK_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatCK.SetFocus
End Sub

Private Sub txtPassRiwayatDiagnosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatDiagnosa.SetFocus
End Sub

Private Sub txtPassRiwayatHasilPenunjang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatHasilPenunjang.SetFocus
End Sub

Private Sub txtPassRiwayatKecelakaan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatKecelakaan.SetFocus
End Sub

Private Sub txtPassRiwayatKonsul_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatKonsul.SetFocus
End Sub

Private Sub txtPassRiwayatPemeriksaan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatPemeriksaan.SetFocus
End Sub

Private Sub txtPassRiwayatTM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanRiwayatTM.SetFocus
End Sub

Private Sub txtPasswordPelayananTindakan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then cmdLanjutkanPelayananTindakan.SetFocus
End Sub

Private Sub txtTutupOA_Click()
    txtUserPemakaianOA.Text = ""
    txtPassPelayananOA.Text = ""
End Sub

Private Sub txtUsernamePelayananTindakan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPasswordPelayananTindakan.SetFocus
End Sub

Private Sub txtUserPemakaianOA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassPelayananOA.SetFocus
End Sub

Private Sub txtUserRiwayatCK_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatCK.SetFocus
End Sub

Private Sub txtUserRiwayatCM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassCM.SetFocus
End Sub

Private Sub txtUserRiwayatDiagnosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatDiagnosa.SetFocus
End Sub

Private Sub txtUserRiwayatHasilPenunjang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatHasilPenunjang.SetFocus
End Sub

Private Sub txtUserRiwayatKecelakaan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatKecelakaan.SetFocus
End Sub

Private Sub txtUserRiwayatKonsul_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatKonsul.SetFocus
End Sub

Private Sub txtUserRiwayatPemeriksaan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatPemeriksaan.SetFocus
End Sub

Private Sub txtUserRiwayatTM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then txtPassRiwayatTM.SetFocus
End Sub

'Untuk meload riwayat pemeriksaan ECG
Public Sub subLoadRiwayatPemeriksaanECG()
    On Error GoTo Errload
    Dim arr() As String
    Call ComboEcg.Clear
    arr = Split(MDIUtama.Device, ";")
    Dim i As Integer
    For i = 0 To UBound(arr)
        If (Trim(arr(i)) = "" Or arr(i) = "PATH") Then
        
        Else
            ComboEcg.AddItem UCase(arr(i))
        End If
    Next i
    'strSQL = "Select KdAlatEcg, NamaAlatEcg from T_AlatECG where StatusAktif = 'T'"
    'Call msubDcSource(dcAlatecg, rs, strSQL)
    strSQL = "select * from ECG_DiagnosisView where NoCM='" & mstrNoCM & "'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    With dgDataEkg
        Set .DataSource = rs
        .Columns("ID").Width = 0
        .Columns("NoCM").Width = 0
        .Columns("PathFile").Width = 0
        .Columns("Diagnosis").Width = 3100
        .Columns("Interpretasi").Width = 6000
        .Columns(5).Width = 0
    End With
    Exit Sub
Errload:
    Call msubPesanError
End Sub

Public Sub subLoadRekapPemeriksaanECG()
'    On Error GoTo errLoad
'    strSQL = "Select NoLab_Rad, [Ruang Pemeriksa], [Dokter Pemeriksa], TglPendaftaran, TglHasil, [Asal Rujukan], [Ruangan Perujuk], [Dokter Perujuk], KdInstalasi from V_RiwayatHasilPemeriksaan where nocm = '" & mstrNoCM & "'"
'    msubRecFO rs, strSQL
'    Set dgHasilPemeriksaan.DataSource = rs
'    dgHasilPemeriksaan.Columns("KdInstalasi").Width = 0
'    Exit Sub
'errLoad:
'    Call msubPesanError
End Sub

Public Sub PostingHutangPenjaminPasien_AU(strStatus As String)
    On Error GoTo hell_
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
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
