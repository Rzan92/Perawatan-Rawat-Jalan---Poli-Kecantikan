VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmRegistrasiRJPenunjang 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Registrasi Rawat Jalan"
   ClientHeight    =   5655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12030
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmRegistrasiRJPenunjang.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5655
   ScaleWidth      =   12030
   Begin VB.Frame fraCetakLengkap 
      Caption         =   "&Cetak Lengkap"
      Height          =   2655
      Left            =   1080
      TabIndex        =   61
      Top             =   2520
      Visible         =   0   'False
      Width           =   3735
      Begin VB.CheckBox chkSuratBuktiPelayananRawatJalan 
         Caption         =   "&Cetak Bukti Pelayanan Rawat Jalan"
         Height          =   255
         Left            =   120
         TabIndex        =   69
         Top             =   1800
         Width           =   3495
      End
      Begin VB.CheckBox chkTracer 
         Caption         =   "&Cetak Tracer"
         Height          =   255
         Left            =   120
         TabIndex        =   68
         Top             =   1440
         Width           =   2415
      End
      Begin VB.CheckBox chkBarcodePenunjang 
         Caption         =   "&Cetak Barcode RM"
         Height          =   255
         Left            =   120
         TabIndex        =   66
         Top             =   1080
         Width           =   2415
      End
      Begin VB.CheckBox chkKartuPasien 
         Caption         =   "&Cetak Kartu Pasien"
         Height          =   255
         Left            =   120
         TabIndex        =   65
         Top             =   720
         Width           =   1935
      End
      Begin VB.CommandButton cmdTutupCetak 
         BackColor       =   &H008080FF&
         Caption         =   "&Tutup"
         Height          =   375
         Left            =   2160
         Style           =   1  'Graphical
         TabIndex        =   64
         Top             =   2160
         Width           =   1455
      End
      Begin VB.CommandButton cmdCetak 
         BackColor       =   &H0080FFFF&
         Caption         =   "&Cetak"
         Height          =   375
         Left            =   600
         Style           =   1  'Graphical
         TabIndex        =   63
         Top             =   2160
         Width           =   1455
      End
      Begin VB.CheckBox chkBuktiPendaftaran 
         Caption         =   "&Bukti Pendaftaran"
         Height          =   255
         Left            =   120
         TabIndex        =   62
         Top             =   360
         Width           =   2775
      End
   End
   Begin VB.ComboBox cbojnsPrinter 
      Height          =   330
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   67
      Top             =   0
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtFormPengirim 
      Height          =   375
      Left            =   720
      TabIndex        =   55
      Top             =   960
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.Frame Frame3 
      Caption         =   "Data Registrasi Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   0
      TabIndex        =   22
      Top             =   2520
      Width           =   12015
      Begin MSDataListLib.DataCombo dcDokter 
         Height          =   360
         Left            =   3480
         TabIndex        =   12
         Top             =   1440
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   714
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcInstalasi 
         Height          =   360
         Left            =   480
         TabIndex        =   16
         Top             =   2160
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   714
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcRuangan 
         Height          =   405
         Left            =   4560
         TabIndex        =   9
         Top             =   720
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   714
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcKelas 
         Height          =   360
         Left            =   8520
         TabIndex        =   18
         Top             =   2280
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   714
         _Version        =   393216
         Enabled         =   0   'False
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComCtl2.DTPicker dtpTglPendaftaran 
         Height          =   360
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   635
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
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   127598595
         UpDown          =   -1  'True
         CurrentDate     =   38061
      End
      Begin MSDataListLib.DataCombo dcKelompokPasien 
         Height          =   360
         Left            =   240
         TabIndex        =   11
         Top             =   1440
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   714
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcJenisKelas 
         Height          =   360
         Left            =   2520
         TabIndex        =   17
         Top             =   2160
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   714
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcSubInstalasi 
         Height          =   360
         Left            =   6600
         TabIndex        =   13
         Top             =   1440
         Width           =   4245
         _ExtentX        =   7488
         _ExtentY        =   714
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcRujukanRI 
         Height          =   405
         Left            =   8640
         TabIndex        =   10
         Top             =   720
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   714
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcKelasPelayanan 
         Height          =   405
         Left            =   2280
         TabIndex        =   8
         Top             =   720
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   714
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Pelayanan"
         Height          =   210
         Left            =   2280
         TabIndex        =   57
         Top             =   480
         Width           =   1260
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Dokter Pemeriksa"
         Height          =   210
         Left            =   3480
         TabIndex        =   53
         Top             =   1200
         Width           =   1425
      End
      Begin VB.Label lblRegistrasiInap 
         AutoSize        =   -1  'True
         Caption         =   "Asal Rujukan"
         Height          =   240
         Index           =   0
         Left            =   8700
         TabIndex        =   42
         Top             =   480
         Width           =   1110
      End
      Begin VB.Label lblRegistrasiInap 
         AutoSize        =   -1  'True
         Caption         =   "SMF (Kasus Penyakit)"
         Height          =   240
         Index           =   2
         Left            =   6600
         TabIndex        =   40
         Top             =   1200
         Width           =   1845
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Pendaftaran"
         Height          =   240
         Left            =   360
         TabIndex        =   37
         Top             =   2160
         Visible         =   0   'False
         Width           =   1515
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Penjamin"
         Height          =   240
         Left            =   240
         TabIndex        =   31
         Top             =   1200
         Width           =   1275
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Pendaftaran"
         Height          =   240
         Left            =   240
         TabIndex        =   30
         Top             =   480
         Width           =   1425
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Kelas Pelayanan"
         Height          =   240
         Left            =   8520
         TabIndex        =   25
         Top             =   2040
         Width           =   1380
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Ruangan Pemeriksaan / Perawatan"
         Height          =   360
         Left            =   4560
         TabIndex        =   24
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Instalasi Pemeriksaan"
         Height          =   240
         Left            =   1800
         TabIndex        =   23
         Top             =   2040
         Width           =   1860
      End
   End
   Begin VB.TextBox txtHari 
      Height          =   375
      Left            =   6960
      TabIndex        =   51
      Text            =   "Text1"
      Top             =   840
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtKdDokter 
      Height          =   375
      Left            =   2760
      TabIndex        =   50
      Top             =   960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtNoReservasi 
      Height          =   375
      Left            =   4920
      TabIndex        =   49
      Text            =   "Text1"
      Top             =   840
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Frame fraAntrian 
      Height          =   855
      Left            =   8040
      TabIndex        =   45
      Top             =   720
      Width           =   3975
      Begin VB.TextBox txtKdAntrian 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   14.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   2760
         MaxLength       =   15
         TabIndex        =   46
         Text            =   "0"
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Kode Antrian"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   15.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   2
         Left            =   360
         TabIndex        =   47
         Top             =   120
         Width           =   2250
      End
   End
   Begin VB.TextBox txtNoBKM 
      Height          =   375
      Left            =   2640
      TabIndex        =   44
      Top             =   360
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox txtNoPakai 
      Height          =   495
      Left            =   480
      TabIndex        =   43
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSComctlLib.StatusBar stbInformasi 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   41
      Top             =   5280
      Width           =   12030
      _ExtentX        =   21220
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   5724
            MinWidth        =   1411
            Text            =   "Bukti Pendaftaran (F1)"
            TextSave        =   "Bukti Pendaftaran (F1)"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   5725
            MinWidth        =   1412
            Text            =   "Pasien Baru Ctrl+B"
            TextSave        =   "Pasien Baru Ctrl+B"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   5197
            MinWidth        =   884
            Text            =   "Cari Pasien (F3)"
            TextSave        =   "Cari Pasien (F3)"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Visible         =   0   'False
            Object.Width           =   3731
            MinWidth        =   1235
            Text            =   "Lembar Masuk Ctrl+R"
            TextSave        =   "Lembar Masuk Ctrl+R"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
            Text            =   "Cetak Bukti Pelayanan IRJA (F8)"
            TextSave        =   "Cetak Bukti Pelayanan IRJA (F8)"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Text            =   "C. Medis Ctrl+M"
            TextSave        =   "C. Medis Ctrl+M"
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
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   0
      TabIndex        =   29
      Top             =   4440
      Width           =   12015
      Begin VB.CommandButton cmdCetakLengkap 
         BackColor       =   &H0080FFFF&
         Caption         =   "&Cetak Lengkap"
         Height          =   495
         Left            =   4800
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdTindakan 
         Caption         =   "Rujukan && Pemeriksaan"
         Enabled         =   0   'False
         Height          =   495
         Left            =   6600
         Style           =   1  'Graphical
         TabIndex        =   54
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdRujukan 
         Caption         =   "&Data Rujukan"
         Enabled         =   0   'False
         Height          =   495
         Left            =   4800
         TabIndex        =   20
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdSimpan 
         BackColor       =   &H0080FF80&
         Caption         =   "&Simpan"
         Height          =   495
         Left            =   8400
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdTutup 
         BackColor       =   &H008080FF&
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   10200
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdAsuransiP 
         Caption         =   "&Asuransi Pasien"
         Enabled         =   0   'False
         Height          =   495
         Left            =   8400
         TabIndex        =   19
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   1095
      Left            =   0
      TabIndex        =   26
      Top             =   1440
      Width           =   12015
      Begin VB.ComboBox cboJK 
         Enabled         =   0   'False
         Height          =   330
         ItemData        =   "frmRegistrasiRJPenunjang.frx":0CCA
         Left            =   7080
         List            =   "frmRegistrasiRJPenunjang.frx":0CD4
         TabIndex        =   56
         Top             =   600
         Width           =   1575
      End
      Begin VB.Frame Frame4 
         Caption         =   "Umur"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   850
         Left            =   8760
         TabIndex        =   32
         Top             =   150
         Width           =   3135
         Begin VB.TextBox txtHr 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   360
            Left            =   1920
            MaxLength       =   6
            TabIndex        =   5
            Top             =   330
            Width           =   375
         End
         Begin VB.TextBox txtBln 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   360
            Left            =   1080
            MaxLength       =   6
            TabIndex        =   4
            Top             =   330
            Width           =   375
         End
         Begin VB.TextBox txtThn 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   360
            Left            =   240
            MaxLength       =   6
            TabIndex        =   3
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "hr"
            Height          =   270
            Left            =   2400
            TabIndex        =   35
            Top             =   360
            Width           =   195
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "bln"
            Height          =   270
            Left            =   1560
            TabIndex        =   34
            Top             =   360
            Width           =   270
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "thn"
            Height          =   270
            Left            =   720
            TabIndex        =   33
            Top             =   360
            Width           =   315
         End
      End
      Begin VB.TextBox txtJK 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   360
         Left            =   7080
         MaxLength       =   9
         TabIndex        =   2
         Top             =   600
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.TextBox txtNoCM 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   240
         MaxLength       =   12
         TabIndex        =   0
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtNamaPasien 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   390
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   1
         Top             =   600
         Width           =   5175
      End
      Begin VB.CheckBox chkDetailPasien 
         Caption         =   "Detail Pasien"
         Height          =   285
         Left            =   8760
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CheckBox chkPrintKartu 
         Caption         =   "Print Kartu /u Pasien Lama"
         Height          =   375
         Left            =   8760
         TabIndex        =   48
         Top             =   600
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label lblJnsKlm 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Kelamin"
         Height          =   240
         Left            =   7080
         TabIndex        =   36
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "No. RM"
         Height          =   210
         Left            =   240
         TabIndex        =   28
         Top             =   360
         Width           =   585
      End
      Begin VB.Label lblNamaPasien 
         AutoSize        =   -1  'True
         Caption         =   "Nama Pasien"
         Height          =   240
         Left            =   1800
         TabIndex        =   27
         Top             =   360
         Width           =   1710
      End
   End
   Begin VB.TextBox txtNoPendaftaran 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3480
      MaxLength       =   10
      TabIndex        =   38
      Top             =   960
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.Frame fraPEmberitahuan 
      Caption         =   "PEMBERITAHUAN"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   0
      TabIndex        =   58
      Top             =   0
      Visible         =   0   'False
      Width           =   12015
      Begin MSWinsockLib.Winsock ws1 
         Left            =   11640
         Top             =   0
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.CommandButton cmdTTp 
         Caption         =   "tutup"
         Height          =   375
         Left            =   9960
         TabIndex        =   60
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label lblRuangan 
         Caption         =   "Label22"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   600
         TabIndex        =   59
         Top             =   480
         Width           =   11055
      End
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      Caption         =   "No Pendaftaran"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3480
      TabIndex        =   52
      Top             =   720
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   10080
      Picture         =   "frmRegistrasiRJPenunjang.frx":0CEE
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1995
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmRegistrasiRJPenunjang.frx":1A76
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13095
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmRegistrasiRJPenunjang.frx":30D4
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "No. Pendaftaran"
      Height          =   270
      Index           =   0
      Left            =   0
      TabIndex        =   39
      Top             =   1440
      Width           =   1605
   End
End
Attribute VB_Name = "frmRegistrasiRJPenunjang"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
Dim strFilter As String
Dim intRowNow As Integer
Dim strSubInstalasi As String
Dim strNoAntrian As String
Dim dTglberlaku As Date
Dim curTarif As Currency
Dim curTP As Currency
Dim curTRS As Currency
Dim curPemb As Currency
Dim Qstrsql As String
Public tempKelompokPasien As String
Public tmpstrkdpelayanan As String


Dim strOutputKode As String
Dim strDokterPenanggungJawabPenunjang As String

Dim strJK As String
'update aan fauzan 05/06/2013
Dim subPrinterZebra As Printer
Dim x As String
Dim temkdInstalasi As String
Dim strkdruangankasir As String
Dim dbRshy As New ADODB.recordset
Dim strcetakID As String
'Dim TempKodeKelas As String
Dim TempKodeSubinstalasi As String
Dim tempDaftarReservasi As Boolean
Dim TempKdRuanganPoliMCU As String
Dim TempKdRuanganPoliUmum As String
Dim strCetakTreacer As String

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
'    Dim tempPrint As String
'    Call msubRecFO(rsCek, "SELECT Value FROM dbo.SettingGlobal WHERE Prefix = 'RefPrinterKartu'")
'    If UCase(rsCek("Value").value) = UCase("regedit") Then
'        tempPrint = GetStringValue("HKEY_CURRENT_USER\Software\Medifirst2000\Standard", "Kartu")
'        If Right(tempPrint, 1) <> "#" Then tempPrint = Replace(tempPrint, Right(tempPrint, 1), "") 'Replace karakter aneh di belakang nama printer (karakter unik # dibutuhkan)
'    Else
'        tempPrint = ReadINI("Default Printer", "PrinterKartu", "", "C:\SettingPrinter.ini")
'        If tempPrint <> "" Then tempPrint = IIf(Mid(tempPrint, Len(tempPrint), 1) = ";", Replace(tempPrint, ";", ""), tempPrint) 'Replace titik koma, karena Looping dan Percabangan di bawah gak butuh titik koma
'    End If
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
    mstrNoCMBar = mstrNoCM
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
    Printer.Print UCase(txtNamaPasien.Text)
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
            MsgBox "Error: It contain invalid barcode charater", vbOKOnly + vbCritical, "Error"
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


'variable ini digunakan untuk tampungan kdRuangan poli rehab medik
'Dim TempKdRuanganPoliRehapMedik As String


Public Function CheckInstalasiYangDapatInputTindakan(value As String)
    On Error GoTo errLoad
    strSQL = "select value from settingGlobal where Prefix='KdInstalasiInputTindakanDiPendafataran' and value='" & value & "'"
    Call msubRecFO(rs, strSQL)
    If (rs.EOF = False) Then
        CheckInstalasiYangDapatInputTindakan = True
    Else
        CheckInstalasiYangDapatInputTindakan = False
    End If
    Exit Function
errLoad:
    CheckInstalasiYangDapatInputTindakan = False
End Function
Public Function CheckInstalasiYangMendapatkanPelayananOtomatis(value As String)
    On Error GoTo errLoad
    strSQL = "select value from settingGlobal where Prefix='KdInstalasiYangTidakMendapatkanPelayananOtomatis' and value='" & value & "'"
    Call msubRecFO(rs, strSQL)
    If (rs.EOF = False) Then
        CheckInstalasiYangMendapatkanPelayananOtomatis = False
    Else
        CheckInstalasiYangMendapatkanPelayananOtomatis = True
    End If
    Exit Function
errLoad:
    CheckInstalasiYangMendapatkanPelayananOtomatis = True
End Function

Private Sub chkKonsul_Click()
    If chkKonsul.value = vbChecked Then
        cmdPasienKonsul.Visible = True
    Else
        cmdPasienKonsul.Visible = False
    End If
End Sub

Private Sub cmdCetak_Click()
If chkBuktiPendaftaran.value = vbChecked Then
    If cmdSimpan.Enabled = True Then Exit Sub
        Call Form_KeyDown(112, 0)
'                mstrNoPen = txtNoPendaftaran.Text
'                mstrKdInstalasi = dcInstalasi.BoundText
'                strNamaRuanganPeriksaLabel = dcRuangan.Text
'                If dcKelompokPasien.Text <> "UMUM" Then Call PostingHutangPenjaminPasien_AU(mstrNoPen, "A")
'                frm_cetak_label_viewer.Show
'                frm_cetak_label_viewer.tutup
End If

If chkBarcodeRm.value = vbChecked Then
    If txtBarcodeRM.Text = "" Or txtBarcodeRM.Text = 0 Then
            MsgBox "Jumlah cetak minimal 1"
            Exit Sub
        Else
            jmlCetakKartuPasien = CInt(txtBarcodeRM.Text)
        End If

        strSQL1 = " SELECT * " & _
                     " FROM v_CariPasien " & _
                     " Where [No. Cm]='" & txtNoCM & "'"

        Call msubRecFO(rsE, strSQL1)
        
        frmKartuPasienNew.dtTglMskLbl = dtpTglPendaftaran.value
        
        'Tampilan Penunjang
        frmKartuPasienNew.Show
        frmKartuPasienNew.tutup
End If

If chkSuratKet.value = vbChecked Then
    If txtNoPendaftaran.Text = "" Then Exit Sub
            mstrNoPen = txtNoPendaftaran.Text
            mstrNamaDokter = dcDokter.Text
            frmCetakSuratKeterangan.Show
End If

If chkTracer.value = 1 Then
    frm_cetak_label_viewer1.cetakLangsung
End If

If chkSuratBuktiPelayananRawatJalan.value = 1 Then
    Call CetakBuktiPelayananIRJAkhususBPJS
End If

End Sub

Private Sub cmdCetakLengkap_Click()
'    If IsFormActive = True Then
'        fraCetakLengkap.Visible = True
'        IsFormActive = False
'    Else
        fraCetakLengkap.Visible = True
'        IsFormActive = True
'    End If
End Sub

Private Sub cmdPasienKonsul_Click()
    If cmdPasienKonsul.BackColor = &HFFFFFF Then
        cmdPasienKonsul.BackColor = &H8080FF
    Else
        cmdPasienKonsul.BackColor = &HFFFFFF
    End If
End Sub

Private Sub cmdTTp_Click()
fraPEmberitahuan.Visible = False
End Sub

Private Sub cmdTutupCetak_Click()
    fraCetakLengkap.Visible = False
    IsFormActive = True
End Sub

Private Sub dcDokter_LostFocus()
    mstrKdDokter = dcRuangan.BoundText
End Sub

Private Sub Dckelaspelayanan_Change()
'    dcRuangan.Text = ""
End Sub

Private Sub Dckelaspelayanan_GotFocus()

'    strSQL5 = "Select KdKelas, DeskKelas from KelasPelayanan where KdKelas in (Select value from SettingGlobal where prefix = 'KelasRawatJalan')"
'    Call msubDcSource(dcKelasPelayanan, rs5, strSQL5)
''
End Sub

Private Sub dcKelasPelayanan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcKelasPelayanan.MatchedWithList = True Then dcRuangan.SetFocus
    End If
End Sub

Private Sub Dckelaspelayanan_LostFocus()
'    If dcKelasPelayanan.MatchedWithList = True Then dcRuangan.SetFocus
End Sub

'Public Sub dcRuangan_Change()
'On Error GoTo hell
''------------------------------------------------------------ Edited By Dayz ---------------------------------------------------------
''--------------------------------------------------- Untuk Load DATA Paket sebelumnya -------------------------------------------------
''    If dcRuangan.BoundText = TempKdRuanganPoliRehapMedik Then
'''        FraMaks.Visible = True
'''        strSQL = "Select QtyMax,KunjunganKe From PasienDaftarPaketPelayananTM where NoCM='" & txtNoCM.Text & "' and KdRuangan='" & dcRuangan.BoundText & "'"
'''        Call msubRecFO(rs, strSQL)
'''         strSQL2 = "Select Max(KunjunganKe) as KunjunganKe From PasienDaftarPaketPelayananTM  where NoCM='" & txtNoCM.Text & "' and KdRuangan='" & dcRuangan.BoundText & "'"
''
''        strSQL2 = "Select Max(KunjunganKe) as KunjunganKe,QtyMax,KdPaket,KdSubInstalasi,KdKelompokPasien,IdDokter,KdRujukanAsal,NamaDokter From V_LoadDataPaket  where NoCM='" & txtNoCM.Text & "' and KdRuangan='" & dcRuangan.BoundText & "' " & _
''                  "Group by KunjunganKe,QtyMax,KdPaket,KdSubInstalasi,KdKelompokPasien,IdDokter,KdRujukanAsal,NamaDokter"
''        Call msubRecFO(rs2, strSQL2)
''
''        If rs2.EOF = False Then
''            If rs2.Fields("KunjunganKe").value > rs2.Fields("QtyMax").value Then
''                lblKonsul.Caption = "Kontrol Ke: 1"
''                txtMaks.Text = ""
''                MsgBox "Pasien sudah melewati batas kunjungan maksimal", vbCritical, "Validasi": Exit Sub
''                strSQL3 = "delete PasienDaftarPaketPelayananTM where NoCM='" & txtNoCM.Text & "' and KdRuangan='" & dcRuangan.BoundText & "'"
''                Call msubRecFO(rs3, strSQL3)
''                txtMaks.Text = ""
''                 lblKonsul.Caption = "Kunj. ke: 1"
''            End If
''            lblKonsul.Caption = "Kontrol Ke: " & rs2.Fields("KunjunganKe").value + 1
''            txtMaks.Enabled = False
''            txtMaks.Text = rs2.Fields("QtyMax").value
''            dcRujukanRI.BoundText = rs2.Fields("KdRujukanAsal")
''            dcKelompokPasien.BoundText = rs2.Fields("KdKelompokPasien")
''            chkPaket.Enabled = True
''            chkPaket.value = 1
''            dcPaket.BoundText = rs2.Fields("KdPaket")
''            dcDokter.Text = IIf(IsNull(rs2("NamaDokter").value), "", rs2("NamaDokter").value)
''            dcDokter.BoundText = IIf(IsNull(rs2("IdDokter").value), "", rs2("IdDokter").value)
''            Call dcDokter_GotFocus
''    Else
'''        FraMaks.Visible = False
''   End If
''End If
'Exit Sub
'hell:
'    Call msubPesanError
'End Sub
''
''Private Sub dcRujukanRI_Click(Area As Integer)
'''Call dcRujukanRI_KeyPress(13)
''End Sub
''
''Private Sub dcSubInstalasi_Click(Area As Integer)
'''    Call dcSubInstalasi_KeyPress(13)
''End Sub

Private Sub dcRuangan_Change()
    dcKelasPelayanan.BoundText = "04"
    dcRuangan.BoundText = mstrKdRuangan
End Sub

Private Sub dtpTglPendaftaran_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then dcRuangan.SetFocus
End Sub

Private Sub optGdLama_Click()
dcRuangan.Text = ""
End Sub

Private Sub optGdUtama_Click()
dcRuangan.Text = ""
End Sub

Private Sub txtNamaPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboJK.SetFocus
End Sub
Private Sub cboJK_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtThn.SetFocus
End Sub

Private Sub subLoadData()
    sRuangPeriksa = dcRuangan.Text
    sNamaPasien = txtNamaPasien.Text
    sJK = cboJK.Text
    sUmur = txtThn.Text & " th " & txtBln.Text & " bl " & txtHr.Text & " hr"
    sAlamat = ""
    sPenjamin = dcKelompokPasien.Text
    sKelas = dcJenisKelas.Text
    sNoBed = dcNoBedRI.Text
    iNoAntrian = strNoAntrian
End Sub

'Store procedure untuk mengisi struk billing pasien
Private Function sp_AddStrukBuktiKasMasuk() As Boolean
On Error GoTo errLoad
    Dim strLokal As String
    sp_AddStrukBuktiKasMasuk = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("TglBKM", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdCaraBayar", adChar, adParamInput, 2, "01")
        .Parameters.Append .CreateParameter("KdJenisKartu", adChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("NamaBank", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("NoKartu", adVarChar, adParamInput, 50, Null)
        .Parameters.Append .CreateParameter("AtasNama", adVarChar, adParamInput, 50, Null)
       ' If CCur(txtJmlUang.Text) > CCur(lblTotalTagihan.Caption) Then
        '    .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , CCur(lblTotalTagihan.Caption))
        'Else
        .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , mcurAll_HrsDibyr)
        'End If
'        .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , CCur(txtJmlUang.Text))
        .Parameters.Append .CreateParameter("Administrasi", adCurrency, adParamInput, , 0)
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, "176")
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, noidpegawai)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("OutputNoBKM", adChar, adParamOutput, 10, Null)
        
        .ActiveConnection = dbConn
        .CommandText = "Add_StrukBuktiKasMasukPelayananPasien"
        .CommandType = adCmdStoredProc
        .Execute
    
        If .Parameters("RETURN_VALUE").value <> 0 Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Struk Billing Pasien", vbCritical, "Validasi"
            sp_AddStrukBuktiKasMasuk = False
        Else
            If Not IsNull(.Parameters("OutputNoBKM").value) Then txtNoBKM.Text = .Parameters("OutputNoBKM").value
            If Len(txtNoBKM.Text) = 0 Then
                strLokal = "SELECT NoBKM from StrukBuktiKasMasuk where tglBKM = '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "' and kdRuangan = '176' and idUser = '" & noidpegawai & "'"
                Call msubRecFO(rs, strLokal)
                txtNoBKM.Text = rs("NoBKM").value
            End If
            Call Add_HistoryLoginActivity("Add_StrukBuktiKasMasukPelayananPasien")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    
Exit Function
errLoad:
    sp_AddStrukBuktiKasMasuk = False
    Call msubPesanError("-Add_StrukBuktiKasMasukPelayananPasien")
End Function

'Store procedure untuk mengisi struk billing pasien
Private Function sp_AddStruk(ByVal adoCommand As ADODB.Command, strStsByr As String) As Boolean
    On Error GoTo errLoad
    Dim strLokal As String
    sp_AddStruk = True
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoBKM", adChar, adParamInput, 10, mstrNoBKM)
        .Parameters.Append .CreateParameter("OutputNoStruk", adChar, adParamOutput, 10, Null)
        .Parameters.Append .CreateParameter("TglStruk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, mstrNoCM)
        .Parameters.Append .CreateParameter("KdKelompokPasien", adChar, adParamInput, 2, dcKelompokPasien.BoundText)
        If dcKelompokPasien.BoundText = "01" Then
            .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, "2222222222")
        Else
            .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, typAsuransi.strIdPenjamin)
        End If
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, "176")
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, noidpegawai)
        .Parameters.Append .CreateParameter("TotalBiaya", adCurrency, adParamInput, , CCur(mcurBayar))
        .Parameters.Append .CreateParameter("JmlHutangPenjamin", adCurrency, adParamInput, , CCur(mcurAll_TP))
        .Parameters.Append .CreateParameter("JmlTanggunganRS", adCurrency, adParamInput, , CCur(mcurAll_TRS))
        .Parameters.Append .CreateParameter("JmlPembebasan", adCurrency, adParamInput, , CCur(mcurAll_Pemb))
        .Parameters.Append .CreateParameter("JmlHrsDibayar", adCurrency, adParamInput, , CCur(mcurAll_HrsDibyr))
        .Parameters.Append .CreateParameter("JmlDiscount", adCurrency, adParamInput, , "0")
      
        .ActiveConnection = dbConn
        .CommandText = "Add_NoStrukPelayananPasien"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Struk Billing Pasien", vbCritical, "Validasi"
            sp_AddStruk = False
        Else
            If Not IsNull(.Parameters("OutputNoStruk").value) Then mstrNoStruk = .Parameters("OutputNoStruk").value
            If Len(mstrNoStruk) = 0 Then
                strLokal = "SELECT NoStruk from StrukPelayananPasien where tglStruk = '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "' and NoPendaftaran = '" & mstrNoPen & "' and NoCM = '" & mstrNoCM & "' and idUser = '" & noidpegawai & "'"
                Call msubRecFO(rs, strLokal)
                mstrNoStruk = rs("NoStruk").value
            End If
            Call Add_HistoryLoginActivity("Add_NoStrukPelayananPasien")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    msubPesanError ("-Add_NoStrukPelayananPasien")
End Function

Private Sub CboNamaPoli_Keypress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dcSubInstalasi.SetFocus
End If
End Sub

Private Sub chkDetailPasien_Click()
    If chkDetailPasien.value = 1 Then
        strPasien = "View"
        strRegistrasi = "PasienLama"
        Load frmPasienBaru
        frmPasienBaru.Show
    Else
        Unload frmPasienBaru
        Unload frmDetailPasien
    End If
End Sub

Private Sub chkDetailPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dtpTglPendaftaran.SetFocus
End Sub

Private Sub chkDiriSendiri_Click()
    On Error GoTo errLoad
    If chkDiriSendiri.value = vbChecked Then
        strSQL = "SELECT NamaLengkap, Alamat, Telepon,Propinsi,Kota,Kecamatan,Kelurahan,RTRW,Kodepos FROM Pasien WHERE NocM='" & txtNoCM.Text & "'"
        Call msubRecFO(rs, strSQL)
        If rs.RecordCount <> 0 Then
            txtNamaRI.Text = rs("NamaLengkap").value
            txtAlamatRI.Text = IIf(IsNull(rs("Alamat").value), "-", rs("Alamat").value)
            txtTlpRI.Text = IIf(IsNull(rs("Telepon")), "-", rs("Telepon").value)
            dcPropinsiPJ.Text = IIf(IsNull(rs("Propinsi")), "-", rs("Propinsi"))
            dcKotaPJ.Text = IIf(IsNull(rs("Kota")), "-", rs("Kota"))
            dcKecamatanPJ.Text = IIf(IsNull(rs("Kecamatan")), "-", rs("Kecamatan"))
            dcKelurahanPJ.Text = IIf(IsNull(rs("Kelurahan")), "-", rs("Kelurahan"))
            
            'load Pekerjaan Pasien
            strSQL = "SELECT Pekerjaan FROM detailPasien WHERE NocM='" & txtNoCM.Text & "'"
            Call msubRecFO(rs, strSQL)
            dcPekerjaanPJ.Text = IIf(rs.RecordCount = 0, "-", rs("Pekerjaan"))
            
        Else
        txtNamaRI.Text = ""
        txtAlamatRI.Text = ""
        txtTlpRI.Text = ""
        dcPropinsiPJ.Text = ""
        dcKotaPJ.Text = ""
        dcKecamatanPJ.Text = ""
        dcKelurahanPJ.Text = ""
        End If
    Else
        txtNamaRI.Text = ""
        txtAlamatRI.Text = ""
        txtTlpRI.Text = ""
        dcPropinsiPJ.Text = ""
        dcKotaPJ.Text = ""
        dcKecamatanPJ.Text = ""
        dcKelurahanPJ.Text = ""
    End If
    dcHubungan.BoundText = ""
    Exit Sub
errLoad:
    msubPesanError
End Sub

Private Sub chkDiriSendiri_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If chkDiriSendiri.value = vbChecked Then
            cmdSimpan.SetFocus
        Else
            txtNamaRI.SetFocus
        End If
    End If
End Sub

Private Sub chkPaket_Click()
    If chkPaket.value = 1 Then
'        FraMaks.Enabled = True
''        txtMaks.SetFocus
        dcPaket.Enabled = True
        dcPaket.SetFocus
    Else
'        FraMaks.Enabled = False
'        txtMaks.Text = ""
        dcPaket.Enabled = False
        dcPaket.Text = ""
    End If
End Sub

Private Sub cmdAsuransiP_Click()
On Error GoTo hell_
    'Me.Enabled = False
    mblnTemp = True
    mstrNoPen = ""
    mstrNoCM = txtNoCM.Text
    mstrKdJenisPasien = dcKelompokPasien.BoundText
    mstrKdInstalasi = dcInstalasi.BoundText
'    mstrKdPenjaminPasien = "2222222222"
    With frmUbahJenisPasien
        blnFormLoad = True
        .TglMasukPel = dtpTglPendaftaran.value
        .Show
        .txtNamaFormPengirim.Text = "tampung"
        .txtNoCM.Text = mstrNoCM
        .txtNoTlpPasien.Text = mstrNoTelepon
        .txtJK.Text = cboJK.Text
        .txtThn.Text = txtThn.Text
        .txtBln.Text = txtBln.Text
        .txtHr.Text = txtHr.Text
        .txttglpendaftaran.Text = dtpTglPendaftaran.value
        .lblNoPendaftaran.Visible = False
        .txtNoPendaftaran.Visible = False
        .dcJenisPasien.BoundText = mstrKdJenisPasien
        mstrKdRuanganPasien = dcRuangan.BoundText
'        If mblnAdmin = True Then
'            .dcJenisPasien.Enabled = True
'        Else
'            .dcJenisPasien.Enabled = False
'        End If
'        .dcPenjamin.BoundText = mstrKdPenjaminPasien
        .dcAsalRujukan.BoundText = dcRujukanRI.BoundText
'        If bolmunculantrian = True Then
            If dcKelompokPasien.Text = "JKN" Then
                If .dcPenjamin.Text = "" Then .dcPenjamin.BoundText = "0000000001"
                If .dcPerusahaan.Text = "" Then .dcPerusahaan.BoundText = "0010"
            End If
'        End If
        .dcJenisPasien.Enabled = False
'        .txtNoKartuPA.SetFocus
        .dtpTglDiRujuk.value = .TglMasukPel
        .dtpTglSJP.value = .TglMasukPel
        
    End With
Exit Sub
hell_:
    msubPesanError
End Sub

'Private Sub cmdOrder_Click()
'On Error GoTo Gabril
'    fraOrder.Visible = True
'    fraOrder.Top = -120
'    fraOrder.Left = 2760
'    optTindakan.value = False
'    optObat.value = False
'Exit Sub
'Gabril:
'    Call msubPesanError
'End Sub

Private Sub cmdRujukan_Click()
On Error GoTo hell_
If dcRujukanRI.BoundText = "01" Then cmdTutup.SetFocus: Exit Sub   ' datang sendiri"
    With frmRujukan
        .Show
        .txtNoCM.Text = txtNoCM
        .txtNamaPasien.Text = txtNamaPasien.Text
        .txtJK.Text = cboJK.Text
        .txtThn.Text = txtThn.Text
        .txtBln.Text = txtBln.Text
        .txtHr.Text = txtHr.Text
        .txtNoPendaftaran.Text = txtNoPendaftaran.Text
        .dcRujukanAsal.Text = dcRujukanRI.Text
        mstrKdInstalasiPerujuk = dcRujukanRI.BoundText
    End With
Exit Sub
hell_:
    msubPesanError
End Sub

'Store procedure untuk mengisi biaya pelayanan pasien
Private Function sp_BiayaPelayanan(ByVal adoCommand As ADODB.Command, strKdPelayananRS As String, curTarif As Currency) As Boolean
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText) 'mstrKdRuanganPasien)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, strKdPelayananRS)
        
'lihat dari registrasiall
        If TempKodeKelas = "" Then
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelas.BoundText)
        Else
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, TempKodeKelas)
        End If
                        
        .Parameters.Append .CreateParameter("StatusCITO", adChar, adParamInput, 1, "T")
        .Parameters.Append .CreateParameter("Tarif", adInteger, adParamInput, , curTarif)
        .Parameters.Append .CreateParameter("JmlPelayanan", adInteger, adParamInput, , 1)
        .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(Now, "yyyy/MM/dd HH:mm:ss"))
        ' .Parameters.Append .CreateParameter("TglPelayanan", adDate, adParamInput, , Format(penamwaktu, "yyyy/MM/dd HH:mm:ss"))
         'untuk nambah 1 detik
        ' penamwaktu = DateAdd("s", 1, penamwaktu)
         
        .Parameters.Append .CreateParameter("NoLab_Rad", adChar, adParamInput, 10, Null)
        
        If dcDokter.BoundText = "" Then
            .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strIDPegawaiAktif)
        Else
            .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, dcDokter.BoundText)
        End If
        
        .Parameters.Append .CreateParameter("StatusAPBD", adChar, adParamInput, 2, "01")
        .Parameters.Append .CreateParameter("KdJenisTarif", adChar, adParamInput, 2, dcKelasPelayanan.BoundText)
        .Parameters.Append .CreateParameter("TarifCito", adInteger, adParamInput, , 0)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("IdPegawai2", adChar, adParamInput, 10, Null)
'        .Parameters.Append .CreateParameter("KdRumahSakit", adChar, adParamInput, 3, IIf(f_KdRSLuar = "", Null, f_KdRSLuar))
'        .Parameters.Append .CreateParameter("NamaRumahSakit", adVarChar, adParamInput, 100, IIf(txtRsLuar.Text = "", Null, txtRsLuar.Text))
'        .Parameters.Append .CreateParameter("Alamat", adVarChar, adParamInput, 150, Null)
'        .Parameters.Append .CreateParameter("OutputKdRumahSakit", adChar, adParamOutput, 3, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_BiayaPelayanan"
        .CommandType = adCmdStoredProc
        .Execute
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Biaya Pelayanan Pasien", vbCritical, "Validasi"
            Call deleteADOCommandParameters(adoCommand)
            Set adoCommand = Nothing
            sp_BiayaPelayanan = False
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
        sp_BiayaPelayanan = True
    End With
End Function


Private Function sp_Take_TarifBPT(f_KdPelayanan As String) As Currency
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, f_KdPelayanan)
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, mstrKdKelas)
        .Parameters.Append .CreateParameter("KdJenisTarif", adChar, adParamInput, 2, strKdJenisTarif)
        .Parameters.Append .CreateParameter("TarifCito", adCurrency, adParamOutput, , Null)
        .Parameters.Append .CreateParameter("TarifTotal", adCurrency, adParamOutput, , Null)
        .Parameters.Append .CreateParameter("StatusCito", adChar, adParamInput, 1, "T")
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, IIf(chkDilayaniDokter.value = vbChecked, mstrKdDokter, Null))
        .Parameters.Append .CreateParameter("IdDokter2", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("IdDokter3", adChar, adParamInput, 10, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Take_TarifBPT"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").value <> 0 Then
            MsgBox "Ada kesalahan dalam Pengambilan biaya tarif", vbExclamation, "Validasi"
            sp_Take_TarifBPT = 0
            subcurTarifBiayaSatuan = 0
        Else
            sp_Take_TarifBPT = .Parameters("TarifCito").value
            subcurTarifBiayaSatuan = .Parameters("TarifTotal").value
            Call Add_HistoryLoginActivity("Take_TarifBPT")
        End If
    
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
End Function

Private Sub RegPxResumeMedisVisum(ByVal adoCommand As ADODB.Command)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, dcDokter.BoundText)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strIDPegawaiAktif)

        .ActiveConnection = dbConn
        .CommandText = "Add_RegistrasiPasienMasukRJ"
        .CommandType = adCmdStoredProc
        .Execute
        Call openConnection
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Pendaftaran Pasien ke Instalasi Rawat Jalan", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Add_RegistrasiPasienMasukRJ")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Public Sub cmdSimpan_Click()
On Error GoTo hell
Dim strAntrian As String
Dim TglAwalKlik As Date
TglAwalKlik = Now
blnSibuk = True

    If dcRuangan.BoundText = mstrKdRuanganResumeMedik Or dcRuangan.BoundText = mstrKdRuanganVisum Then
        If dcDokter.MatchedWithList = False Then
            MsgBox "Silahkan pilih dokter dahulu", vbExclamation
            dcDokter.SetFocus
            Exit Sub
        End If
    End If

    If dcKelompokPasien.BoundText = "02" Then
        strSQLCek = "SELECT NoCM, NamaRuangan, TglPendaftaran FROM V_Periksa " & _
                    "WHERE (NoCM = '" & txtNoCM.Text & "') AND (YEAR(TglPendaftaran) = YEAR(GETDATE())) AND (MONTH(TglPendaftaran) = MONTH(GETDATE())) AND (DAY(TglPendaftaran) = DAY(GETDATE()))"
        Call msubRecFO(rsCek, strSQLCek)
        If rsCek.EOF = False Then
            MsgBox "Pasien tersebut sudah terdaftar di " & rsCek("NamaRuangan") & " pada hari ini dengan pembayaran JKN. " & _
                    "Silahkan daftarkan pasien dengan: " & vbNewLine & vbNewLine & _
                    "-Pembayaran umum; " & vbNewLine & _
                    "-Sebagai pasien konsul antar poliklinik; atau " & vbNewLine & _
                    "-Daftar pada keesokan hari", vbExclamation, "Perhatian"
            Exit Sub
        End If
    End If
    
    mstrKdRuanganPasien = dcRuangan.BoundText
    strSQL11 = "SELECT * FROM InjekPasienLama WHERE NoCM = '" & txtNoCM.Text & "'"
    Call msubRecFO(rsB, strSQL11)
    If rsB.EOF = True Then
        StrSQL12 = "SELECT * FROM PasienDaftar WHERE NoCM = '" & txtNoCM.Text & "'"
        Call msubRecFO(rs6, StrSQL12)
        If rs6.EOF = False Then
            strPasien = "Lama"
        Else
            strPasien = "Baru"
        End If
    Else
        strPasien = "Lama"
    End If

    If bolPasienReservasi = True And dcDokter.Text = "" Then
        dcDokter.BoundText = mstrIdDokter
    End If
    bolPasienReservasi = False
    cmdRujukan.Enabled = False
    If MstrKdRuanganAntrian = "" Then
        If funcCekValidasi = False Then Exit Sub
    Else
        dcRuangan.BoundText = MstrKdRuanganAntrian
        dcRuangan.Text = mstrNamaRuangan
        Call dcRuangan_LostFocus
    End If
    If dcInstalasi.BoundText = "04" Then
        MsgBox "Pasien harus ada Rujukan dari Dokter", vbInformation, "Konfirmasi"
    End If
    Call msubRecFO(dbRst, "SELECT IdPenjamin FROM PenjaminKelompokPasien WHERE KdKelompokPasien = '" & strKdKelompokPasien & "'")
    If dbRst.EOF = True Then
        MsgBox "Lengkapi dulu data panjamin pasien" & vbNewLine & "" & dcKelompokPasien.Text & "", vbExclamation, "Validasi"
        dcKelompokPasien.SetFocus
        Exit Sub
    End If
    If dbRst(0).value <> "2222222222" And typAsuransi.blnSuksesAsuransi = False Then
        cmdSimpan.SetFocus
        mstrKdInstalasi = dcInstalasi.BoundText
        Call cmdAsuransiP_Click
        Call SubLoadAsuransi
        Exit Sub
    End If

    strSQL = "SELECT NoCM, Ruangan, NamaDokter, TglMasuk FROM V_DaftarAntrianPasienMRS WHERE (NoCM = '" & txtNoCM.Text & "') AND kdruangan = '" & dcRuangan.BoundText & "' AND TglMasuk BETWEEN '" & Format(dtpTglPendaftaran, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(dtpTglPendaftaran, "yyyy/MM/dd 23:59:59") & "' and [Status Periksa] <> 'Sudah' and NoBKM is not null"
    Call msubRecFO(rs, strSQL)
    If Not rs.EOF Then
    MsgBox "Pasien tersebut sudah terdaftar di Rawat Jalan," & vbNewLine & "Ruangan " & rs("Ruangan") & " ", vbCritical, "Perhatian"
            mstrNoCM = ""
            txtNoCM = ""
            subClearData
            fraDokter.Visible = False
            chkDetailPasien.Enabled = False
            txtNoCM.SetFocus
        Exit Sub
    End If
    
    strSQL = "SELECT NoCM, Title + ' ' + [Nama Lengkap] AS NamaPasien FROM V_CariPasien WHERE ([No. CM] = '" & txtNoCM.Text & "' )"
    Call msubRecFO(rsCek, strSQL)
    
    If rsCek.EOF = False Then
        Set rs = Nothing
        Call sp_RegistrasiAll(dbcmd)
        
    Else
        With frmPasienBaruNewRegis
            .Show
            .txtFormPengirim.Text = Me.Name
            .txtKdAntrian.Text = txtKdAntrian.Text
            .chkNoCM.value = vbChecked
            .txtNoCM.Text = txtNoCM.Text
            .txtNamaPasien.Text = txtNamaPasien.Text
            .cboJnsKelaminPasien.Text = cboJK.Text
            .txtTahun.Text = txtThn.Text
            .txtBulan.Text = txtBln.Text
            .txtHari.Text = txtHr.Text
        End With
    Exit Sub
    End If
        
    If txtNoPendaftaran = "" Then
        MsgBox "No Pendaftaran kosong", vbExclamation, "Validasi"
        Exit Sub
    End If
    
    Call msubRecFO(dbRst, "SELECT IdPenjamin FROM PenjaminKelompokPasien WHERE KdKelompokPasien = '" & strKdKelompokPasien & "'")
    If dbRst(0).value = "0000000021" And dcInstalasi.BoundText = "02" Then
        Call sp_AsuransiPasienSJPRS(dbcmd)
    End If

    If chkPrintKartu.value = 1 Then
        Call sp_TempPrintKartu("A", txtNoPendaftaran.Text)
    End If
    
    If CheckInstalasiYangMendapatkanPelayananOtomatis(dcInstalasi.BoundText) Then
        If dcInstalasi.BoundText = "06" Then
        Else
            If sp_PelayananOtomatis() = False Then Exit Sub
        End If
        
        Set rs = Nothing
        strSQL = "select NoPendaftaran from PasienBelumBayar where NoPendaftaran='" & txtNoPendaftaran.Text & "'AND NoCM ='" & txtNoCM.Text & "'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
            dbConn.Execute "Insert into PasienBelumbayar values('" & txtNoPendaftaran.Text & "','" & txtNoCM.Text & "') "
        End If
        
        strCetak = ""
        strCetak = "RJ"
        Set rs = Nothing
        strSQL = "select KdRuangan from RuanganLangsungBayar where KdRuangan='" & mstrKdRuangan & "' and KdKelompokPasien='" & strKdKelompokPasien & "'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
        Call msubRecFO(dbRshy, "select KdRuanganKasir from RuanganLangsungBayar where KdRuangan='" & mstrKdRuangan & "' and KdKelompokPasien='" & strKdKelompokPasien & "'")
        strkdruangankasir = dbRshy(0).value
            dbConn.Execute "execute PostingHutangPenjaminPasien_AU '" & txtNoPendaftaran.Text & "','A' "
            dbConn.Execute "execute Add_StrukPelayananPasienBayarByBackOfficeNew '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "','05','" & txtNoPendaftaran.Text & "','" & txtNoCM.Text & "','Daftar Bayar','" & strkdruangankasir & "','" & strIDPegawai & "' "

        End If
    End If
                
    cmdSimpan.Enabled = False

    Call subEnableButtonReg(True)
    cmdRujukan.Enabled = True
    
    If CheckInstalasiRawatInap(dcInstalasi.BoundText) = True Then
        Call Add_HistoryLoginActivity("Add_RegistrasiPasienMRS+Add_RegistrasiPasienRI+Add_PasienMasukKamar")
    Else
        Call Add_HistoryLoginActivity("Add_RegistrasiPasienMRS")
    End If

    If mstrKdAntrian <> "" Then
        If TempKodeKelas = "" Then
            If Update_AntrianPasienRegistrasi(txtKdAntrian.Text, txtNoCM, dcRuangan.BoundText, dcKelas.BoundText, dcKelompokPasien.BoundText, txtNoPendaftaran.Text, "SELESAI") = False Then Exit Sub
        Else
            If Update_AntrianPasienRegistrasi(txtKdAntrian.Text, txtNoCM, dcRuangan.BoundText, TempKodeKelas, dcKelompokPasien.BoundText, txtNoPendaftaran.Text, "SELESAI") = False Then Exit Sub
        End If
        dbConn.Execute "update antrianpasienregistrasi set statusenabled = 1 where kdantrian='" & mstrKdAntrian & "'"
    End If
    mstrKdAntrian = ""

    strNamaDokter = dcDokter.Text
    If strNoReservasi <> "" Then
        strSQL = "update ReservasiPasien set NoPendaftaran='" & txtNoPendaftaran.Text & "', StatusDaftar='Y'  where NoReservasi='" & strNoReservasi & "'"
        Call msubRecFO(rs, strSQL)
    End If
    
    If CheckInstalasiRawatInap(dcInstalasi.BoundText) = True Then Call Form_KeyDown(121, 2)
    mstrKdAsalRujukan = dcRujukanRI.BoundText
    mstrNoPen = txtNoPendaftaran.Text
    strNamaRuanganPeriksaLabel = dcRuangan.Text
    
    If dcKelompokPasien.Text <> "UMUM" Then Call PostingHutangPenjaminPasien_AU(mstrNoPen, "A")
    
    
    If dcRuangan.BoundText <> mstrKdRuanganPoliMCU And dcRuangan.BoundText <> mstrKdRuanganResumeMedik And dcRuangan.BoundText <> mstrKdRuanganHD And dcRuangan.BoundText <> mstrKdRuanganVisum Then
        If strPasien = "Lama" And (dcInstalasi.BoundText = "02" Or dcInstalasi.BoundText = "06") Then
            Call msubRecFO(rsz, "SELECT Value FROM SettingGlobal WHERE Prefix = 'TracerOtomatis'")
            If rsz.EOF = False Then
                If rsz("Value").value = "Y" Then
                    frm_cetak_label_viewer1.cetakLangsung
                Else
                    Call msubRecFO(rsy, "SELECT NoPendaftaran FROM dbo.tempTracer WHERE NoPendaftaran = '" & txtNoPendaftaran.Text & "'")
                    If rsy.EOF = True Then
                        dbConn.Execute "INSERT INTO dbo.tempTracer VALUES ('" & txtNoPendaftaran.Text & "', 0)"
                    Else
                        dbConn.Execute "UPDATE dbo.tempTracer SET JmlCetak = 0 WHERE NoPendaftaran = '" & txtNoPendaftaran.Text & "'"
                    End If
                End If
            End If
        End If
    End If
    
    If dcRuangan.BoundText = mstrKdRuanganResumeMedik Or dcRuangan.BoundText = mstrKdRuanganVisum Then
        Call RegPxResumeMedisVisum(dbcmd)
    End If
    
    cmdCetakLengkap.Enabled = True
    If SP_PERFORMA(Me.Name, cmdSimpan.Name, "NP:" & txtNoPendaftaran.Text & " KDRP:" & dcRuangan.BoundText & " KDRU:" & mstrKdRuangan, strIDPegawaiAktif, Format(TglAwalKlik, "yyyy-MM-dd HH:mm:ss"), Format(Now, "yyyy-MM-dd HH:mm:ss"), "DONE", ws1.LocalHostName, ws1.LocalIP, "A") Then Exit Sub
    
    MsgBox "Data berhasil disimpan", vbInformation, "Informasi"
    
    'allz kiosk 2018
    If mstrKdAntrian <> "" Then
        strSQL = "update AntrianPasienRegistrasi set NoPendaftaran='" & txtNoPendaftaran.Text & "' where kdAntrian='" & mstrKdAntrian & "'"
        Call msubRecFO(rs, strSQL)
    End If
    'Messaging Socket
    If (dcDokter.BoundText = "") Then
        Call MDIUtama.SendData("BroadcastDokter", "NewPatient@" & mstrNoPen)
        Call MDIUtama.SendData("BroadcastDokter", "Message@Terdapat Pasien Baru untuk Ruangan " & dcRuangan.Text & " dengan no pendaftaran " & mstrNoPen)
    Else
        Call MDIUtama.SendData("" & dcDokter.BoundText, mstrNoPen)
    End If
    
    If bolmunculantrian = True Then
        frmDaftarAntrianRegistrasi_NEW.cmdCari_Click
    End If
    
    Call MDIUtama.SendData("DaftarAntrian", mstrNoPen)
    Call MDIUtama.SendData(dcRuangan.Text, "NewPatient@" & mstrNoPen)
    Call MDIUtama.SendData(dcRuangan.Text, "Message@Terdapat Pasien Baru untuk Ruangan " & dcRuangan.Text & " dengan no pendaftaran " & mstrNoPen)
Exit Sub
hell:
    Call msubPesanError
    Resume 0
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


Private Sub cmdTindakan_Click()
On Error GoTo errLoad
If txtNoCM.Text = "" Then Exit Sub
    
    mstrNoPen = txtNoPendaftaran.Text
    With frmKonsul_OrderPelayanan
        .Show
        .txtNoCMTM.Text = txtNoCM.Text
        .txtNoPendaftaranTM.Text = mstrNoPen

        .txtNamaPasien.Text = txtNamaPasien.Text
        .txtSex.Text = cboJK.Text
        .txtThn.Text = txtThn.Text
        .txtBln.Text = txtBln.Text
        .txtHr.Text = txtHr.Text
        .dcDokterPerujuk.Enabled = False
        .dcRuangan.Enabled = False
        .txtDokter.Enabled = False
        .dcInstalasi.Enabled = False
        .dcInstalasi.BoundText = dcInstalasi.BoundText
      '  .dcRuangan.BoundText = dcRuangan.Text
         strSQL = "Select Kdruangan, NamaRuangan from Ruangan where NamaRuangan='" & dcRuangan.Text & "' "
         Call msubRecFO(rs, strSQL)
        ' strSQL = "Select * from BiayaPelayanan where NoPendaftaran='" & txtNoPendaftaran.Text & "' "
        .dcRuangan.BoundText = rs(0).value
        .dcRuangan.Text = rs(1).value
        '.dcTempatPerujuk.BoundText = dcRujukanRI.BoundText
'        .dcTempatPerujuk.Text = dcRujukanRI.Text
        '.dcTempatPerujuk.SetFocus

        mstrKdKelas = dcKelas.BoundText
        mstrKdSubInstalasi = dcSubInstalasi.BoundText
        mstrValid = ""
        .txtKdDokterTM.Text = mstrKdDokter
        .txtDokter.Text = dcDokter.Text
        
        .txtNamaForm.Text = Me.Name
        .fraDokter.Visible = False
        
    End With
'    cmdTindakan.Enabled = False
    Me.Enabled = False
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub cmdTutup_Click()
On Error GoTo hell
    
If txtFormPengirim.Text = "frmDaftarReservasiPasien" Then frmDaftarReservasiPasien.cmdCari_Click

If cmdSimpan.Enabled = True Then
    Unload Me
Else
'    If CheckInstalasiPenunjang(dcInstalasi.BoundText) Then
'        strSQL = "Select * from BiayaPelayanan where NoPendaftaran='" & txtNoPendaftaran.Text & "' and (year(TglPelayanan)='" & Format(dtpTglPendaftaran, "yyyy") & "' and month(TglPelayanan)='" & Format(dtpTglPendaftaran, "MM") & "' and day(TglPelayanan)='" & Format(dtpTglPendaftaran, "dd") & "')"
'        Call msubRecFO(rs, strSQL)
'        If rs.EOF = True And flagJikaPasienSudahRujukan = False Then
'           If MsgBox("Apakah anda akan keluar tanpa melengkapi Tindakan Pelayanan ?", vbQuestion + vbYesNo, "Konfirmasi") = vbYes Then
'                Unload Me
'           Else
'                cmdTindakan.SetFocus
'           End If
'            Exit Sub
'        End If
'    End If

'//yayang.agus 2014-11-03 validasi sama dgn yg diatas
'    If dcInstalasi.BoundText = "10" Then
'        strSQL = "Select * from BiayaPelayanan where NoPendaftaran='" & txtNoPendaftaran.Text & "' and (year(TglPelayanan)='" & Format(dtpTglPendaftaran, "yyyy") & "' and month(TglPelayanan)='" & Format(dtpTglPendaftaran, "MM") & "' and day(TglPelayanan)='" & Format(dtpTglPendaftaran, "dd") & "')"
'        Call msubRecFO(rs, strSQL)
'        If rs.EOF = True Then
'            MsgBox "Pasien belum terdaftar di ruang Radiologi, silahkan lengkapi Tindakan Pelayanan", vbCritical, "Validasi"
'            cmdTindakan.SetFocus
'            Exit Sub
'        End If
'    End If
'//
    If bolmunculantrian = True Then
        frmDaftarAntrianRegistrasi_NEW.cmdCari_Click
        frmCariPasienNew2.Show
        If frmCariPasienNew.Visible = True Then
            Unload frmCariPasienNew
        End If
        frmCariPasienNew2.Left = frmDaftarAntrianRegistrasi_NEW.Width
        frmCariPasienNew2.Top = 0
    End If
    Unload Me

    
End If
Exit Sub
hell:
End Sub

Private Sub Command1_Click()
If cmdSimpan.Enabled = True Then Exit Sub
    mstrNoCM = Trim(txtNoCM)
    frmCetakCatatanMedis.Show
End Sub

Private Sub dcCaraMasukRI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcCaraMasukRI.MatchedWithList = True Then dcKelasKamarRI.SetFocus
        strSQL = "SELECT KdCaraMasuk, CaraMasuk FROM CaraMasuk where StatusEnabled='1' and (CaraMasuk LIKE '%" & dcCaraMasukRI.Text & "%')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
        dcCaraMasukRI.Text = ""
        Exit Sub
        End If
        dcCaraMasukRI.BoundText = rs(0).value
        dcCaraMasukRI.Text = rs(1).value
    End If
End Sub

Private Sub dcHubungan_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then dcPekerjaanPJ.SetFocus
End Sub

Private Sub dcHubungan_KeyPress(KeyAscii As Integer)
On Error GoTo errLoad

    If KeyAscii = 13 Then
        If Len(Trim(dcHubungan.Text)) = 0 Then cmdSimpan.SetFocus
        If dcHubungan.MatchedWithList = True Then dcPekerjaanPJ.SetFocus
        strSQL = "SELECT Hubungan, NamaHubungan FROM HubunganKeluarga WHERE (NamaHubungan LIKE '%" & dcHubungan.Text & "%') and StatusEnabled='1'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
        dcHubungan.Text = ""
        Exit Sub
        End If
        dcHubungan.BoundText = rs(0).value
        dcHubungan.Text = rs(1).value
       
    End If

Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcInstalasix()
On Error GoTo errLoad

    dcJenisKelas.BoundText = ""
    If dcInstalasi.BoundText = "02" Then 'RJ
        dcJenisKelas.BoundText = "01" 'UMUM
    Else
        dcJenisKelas.BoundText = ""
    End If
    dcSubInstalasi.BoundText = ""
'    Call subTampilRegistrasiRI
    Call subDcSource
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcInstalasi_Change()
On Error GoTo errLoad

    If dcRuangan.BoundText = TempKdRuanganPoliMCU Then
        
        strSQL = "Select QtyMax,KunjunganKe From PasienDaftarPaketPelayananTM where NoCM='" & txtNoCM.Text & "' and KdRuangan='" & dcRuangan.BoundText & "'"
        Call msubRecFO(rs, strSQL)
        
          strSQL2 = "Select Max(KunjunganKe) as KunjunganKe From PasienDaftarPaketPelayananTM where NoCM='" & txtNoCM.Text & "' and KdRuangan='" & dcRuangan.BoundText & "'"
        Call msubRecFO(rs2, strSQL2)
        If rs.EOF = False Then
            
            lblKonsul.Caption = "Kontrol Ke: " & rs2.Fields("KunjunganKe").value + 1
            txtMaks.Enabled = False
            txtMaks.Text = rs.Fields("QtyMax").value
            If rs2.Fields("KunjunganKe").value >= rs.Fields("QtyMax").value Then
                MsgBox "Pasien sudah melewati batas kunjungan maksimal", vbCritical, "Validasi": Exit Sub
                
            End If
        End If
    End If
    

Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcInstalasi_GotFocus()
On Error GoTo errLoad
Dim tempKode As String

    tempKode = dcInstalasi.BoundText

    dcInstalasi.BoundText = tempKode
    mstrKdInstalasi = tempKode
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcInstalasi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcInstalasi.BoundText = "41" Or dcInstalasi.BoundText = "06" Then
            chkPaket.Enabled = True
        Else
            chkPaket.Enabled = False
        End If
        
        dcJenisKelas.SetFocus

    End If
End Sub

Private Sub dcJenisKelas_LostFocus()
If dcJenisKelas.MatchedWithList = True Then dcRuangan.SetFocus
'        strSQL = "SELECT distinct KdDetailJenisJasaPelayanan,DetailJenisJasaPelayanan FROM V_KelasPelayanan where Expr1='1'and (DetailJenisJasaPelayanan LIKE '%" & dcJenisKelas.Text & "%')"
        strSQL = "SELECT distinct KdKelas,Kelas FROM V_KelasPelayanan where Expr1='1'and DetailJenisJasaPelayanan LIKE '%" & dcJenisKelas.Text & "%'"
        Call msubRecFO(rs, strSQL)
        
        If rs.EOF = True Then
        dcKelas.Text = ""
        Exit Sub

End If
        dcKelas.BoundText = rs(0).value
        dcKelas.Text = rs(1).value
        
        TempKodeKelas = rs(0).value
End Sub

Private Sub dcKelas_LostFocus()
'        If dcJenisKelas.MatchedWithList = True Then dcRuangan.SetFocus
'        strSQL = "SELECT distinct KdDetailJenisJasaPelayanan,DetailJenisJasaPelayanan FROM V_InstalasiJenisKelas Where KdInstalasi='" & dcInstalasi.BoundText & "'"
'
'        Call msubRecFO(rs, strSQL)
'        If rs.EOF = True Then
'        dcKelas.Text = ""
'        Exit Sub
'        End If
'        dcKelas.BoundText = rs(0).value
'        dcKelas.Text = rs(1).value

End Sub

Private Sub dcKelasKamarRI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcKelasKamarRI.MatchedWithList = True Then dcNoKamarRI.SetFocus
        strSQL = "SELECT Kdkelas, kelas FROM V_KelasPelayanan WHERE (KdInstalasi IN ('" & dcInstalasi.BoundText & "','08')) AND (KdDetailJenisJasaPelayanan  = '" & dcJenisKelas.BoundText & "') AND (KdKelas IN ('" & dcKelas.BoundText & "','04')) AND (kelas LIKE '%" & dcKelasKamarRI.Text & "%') and Expr3='1'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
        dcKelasKamarRI.Text = ""
        dcNoKamarRI.SetFocus
        Exit Sub
        End If
        dcKelasKamarRI.BoundText = rs(0).value
        dcKelasKamarRI.Text = rs(1).value
    End If
End Sub

Private Sub dcPaket_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtMaks.Text <> "" Then
            If (cmdSimpan.Enabled = True) Then
                cmdSimpan.SetFocus
            End If
        Else
            cmdSimpan.SetFocus
'            FraMaks.Enabled = True
'            txtMaks.Enabled = True
'            txtMaks.SetFocus
        End If
    End If
End Sub

Private Sub dcPaket_LostFocus()
On Error GoTo hell
    If dcRuangan.BoundText = "223" Then
    strSQL = "Select * from SettingGlobal where prefix='kdRuanganMCU'"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
      txtMaks.Text = "0"
      txtMaks.Enabled = False
    
    End If
End If
Exit Sub
hell:
    msubPesanError
End Sub

Private Sub dcPekerjaanPJ_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then txtAlamatRI.SetFocus
End Sub

Private Sub dcPekerjaanPJ_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcPekerjaanPJ.MatchedWithList = True Then txtAlamatRI.SetFocus
        strSQL = "SELECT DISTINCT KdPekerjaan,Pekerjaan FROM Pekerjaan where StatusEnabled='1' and (Pekerjaan LIKE '%" & dcPekerjaanPJ.Text & "%')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then Exit Sub
        dcPekerjaanPJ.BoundText = rs(0).value
        dcPekerjaanPJ.Text = rs(1).value
    End If
End Sub

Public Sub dcRuangan_LostFocus()
'If dcRuangan.MatchedWithList = True Then dcRujukanRI.SetFocus
   strSQLx = "SELECT KdSubInstalasi, NamaSubInstalasi FROM V_SubInstalasiRuangan WHERE KdRuangan = '" & dcRuangan.BoundText & "' and StatusEnabled='1' ORDER BY NamaSubInstalasi"
   Call msubDcSource(dcSubInstalasi, rs, strSQLx)
    
'    If dcInstalasi.BoundText = "06" Then
'        chkKonsul.Visible = True
'        chkKarcis.Visible = True
'        dcPaket.Visible = False
'        chkPaket.Visible = False
'    Else
'        chkKonsul.Visible = False
'        chkKarcis.Visible = False
'        dcPaket.Visible = True
'        chkPaket.Visible = True
'    End If
    
    
    If rs.EOF = True Then
    dcSubInstalasi.Text = ""
    dcInstalasi.Text = ""
    Exit Sub

    End If
    
        dcSubInstalasi.BoundText = rs(0).value
        dcSubInstalasi.Text = rs(1).value
        
        TempKodeSubinstalasi = dcSubInstalasi.BoundText
        
    strSQLx = "select KdInstalasi from Ruangan where KdRuangan like '%" & dcRuangan.BoundText & "%'"
    Call msubRecFO(rsx, strSQLx)
    If rs.EOF = False Then
        dcInstalasi.BoundText = rsx(0).value
        mstrKdInstalasi = rsx(0).value
    End If
    
    If dcRuangan.BoundText = TempKdRuanganPoliRehapMedik Or dcRuangan.BoundText = TempKdRuanganFisioterapi Then
        FraMaks.Visible = True
        strSQL = "Select TOP 1 * from HistoryJumlahKunjungan where NoCM= '" & txtNoCM.Text & "' ORDER BY NoPendaftaran desc "
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
            txtMaks.Text = rs("QtyMax").value
            If dcRuangan.BoundText = TempKdRuanganFisioterapi Then
                lblKonsul.Caption = "Kontrol Ke  : " & rs.Fields("KunjunganKe").value + 1
            Else
                lblKonsul.Caption = "Kontrol Ke  : " & 0
            End If
            
            If rs("QtyMax") <= rs("KunjunganKe") Then
                If MsgBox("Jumlah kontrol sudah melebihi jumlah maksimal Kunjungan" & vbNewLine & "Apakah akan Reset Ulang Kunjungan ?", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then cmdSimpan.Enabled = False: Exit Sub
                    dbConn.Execute "Delete HistoryJumlahKunjungan where NoCM ='" & txtNoCM.Text & "'"
                    txtMaks.Text = 0
                    lblKonsul.Caption = "Kunj. ke  :  1"
                    cmdSimpan.Enabled = True
            End If
        End If
    Else
        'txtMaks.Text = ""
        'lblKonsul.Caption = "Kunj. ke  :  1"
'        FraMaks.Visible = False
    End If
'

'    If dcRuangan.BoundText = TempKdRuanganPoliMCU Or dcRuangan.BoundText = TempKdRuanganPoliUmum Then
'        chkPaket.Enabled = True
'''        chkPaket.SetFocus
'        dcRujukanRI.SetFocus
'    Else
'        chkPaket.Enabled = False
'        chkPaket.value = 0
'        dcPaket.Text = ""
''        cmdSimpan.SetFocus
'    End If
    
    Call CekJenisJasaPelayananRuangan(dcRuangan.Text)

'    strSQL = "select value from settingglobal where prefix = 'KdInstalasiRehabMedik'"
'    Call msubRecFO(rs, strSQL)
'    If dcInstalasi.BoundText = rs(0).value Then
'        chkPaket.Visible = False
'        dcPaket.Visible = False
'        chkKonsul.Visible = True
'        chkKarcis.Visible = True
'    Else
'        chkPaket.Visible = True
'        dcPaket.Visible = True
'        chkKonsul.Visible = False
'        chkKarcis.Visible = False
'    End If
' If dcRuangan.BoundText = TempKdRuanganPoliMCU Then
'    strSQL = "Select * from SettingGlobal where prefix='kdRuanganMCU'"
'    Call msubRecFO(rs, strSQL)
'    If rs.EOF = False Then
'      txtMaks.Text = "0"
'      txtMaks.Enabled = False
    
'    End If
'  End If
  'TempKdRuanganPoliMCU
  
'   If dcRuangan.BoundText = TempKdRuanganPoliRehapMedik Then
'    Call dcRuangan_Change
'   End If
   
End Sub

Private Sub dcRujukanRI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then
        If dcRujukanRI.MatchedWithList = True Then dcKelompokPasien.SetFocus
        strSQL = "SELECT KdRujukanAsal, RujukanAsal FROM RujukanAsal where StatusEnabled='1' and (RujukanAsal LIKE '%" & dcRujukanRI.Text & "%')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
        dcRujukanRI.Text = ""
        Exit Sub
        End If
        dcRujukanRI.BoundText = rs(0).value
        dcRujukanRI.Text = rs(1).value
    End If
End Sub

Private Sub dcRujukanRI_LostFocus()

        strSQL = "SELECT KdRujukanAsal, RujukanAsal FROM RujukanAsal where StatusEnabled='1' and (RujukanAsal LIKE '%" & dcRujukanRI.Text & "%')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
        dcRujukanRI.Text = ""
        Exit Sub
        End If
        dcRujukanRI.BoundText = rs(0).value
        dcRujukanRI.Text = rs(1).value
End Sub

Private Sub dcSubInstalasi_GotFocus()
On Error GoTo errLoad
Dim tempKode As String
    
    tempKode = dcSubInstalasi.BoundText
    Call msubDcSource(dcSubInstalasi, rs, "SELECT KdSubInstalasi, NamaSubInstalasi FROM V_SubInstalasiRuangan WHERE KdRuangan = '" & dcRuangan.BoundText & "' and StatusEnabled='1' ORDER BY NamaSubInstalasi")
    If rs.EOF = False Then
        dcSubInstalasi.BoundText = rs.Fields(0).value
        dcSubInstalasi.Text = rs.Fields(1).value
'        dcSubInstalasi.BoundText = tempKode
'        dcRujukanRI.SetFocus
'    Else
'        dcSubInstalasi.Enabled = True
'        dcSubInstalasi.SetFocus
    End If
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcJenisKelas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dcJenisKelas.MatchedWithList = True Then dcRuangan.SetFocus
        strSQL = "SELECT distinct KdDetailJenisJasaPelayanan,DetailJenisJasaPelayanan FROM V_KelasPelayanan where KdDetailJenisJasaPelayanan is not null "

        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
        dcKelas.Text = ""
        Exit Sub
        End If
        dcKelas.BoundText = rs(0).value
        dcKelas.Text = rs(1).value
        
        dcRuangan.SetFocus
    End If
End Sub

Private Sub dcKelas_Change()
    dcRuangan.Text = ""
End Sub

Private Sub dcKelompokPasien_Change()
   strKdKelompokPasien = dcKelompokPasien.BoundText
   typAsuransi.blnSuksesAsuransi = False
End Sub

Private Sub dcKelompokPasien_KeyPress(KeyAscii As Integer)
'On Error GoTo errLoad
'    If KeyAscii = 13 Then
''        strSQL = "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' and JenisPasien LIKE '%" & dcKelompokPasien.Text & "%' order by JenisPasien "
'        strSQL = "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' and JenisPasien = '" & dcKelompokPasien.Text & "' order by JenisPasien "
'        Call msubRecFO(rs, strSQL)
'        If rs.EOF = True Then Exit Sub
'        dcKelompokPasien.BoundText = rs(0).value
'        dcKelompokPasien.Text = rs(1).value
'
'        If dcKelompokPasien.Text = "" Then
'            dcKelompokPasien.SetFocus
'            Exit Sub
'        End If
'        strKdKelompokPasien = dcKelompokPasien.BoundText
'        Call msubRecFO(dbRst, "SELECT IdPenjamin FROM PenjaminKelompokPasien WHERE KdKelompokPasien = '" & strKdKelompokPasien & "'")
'        If dbRst.EOF = True Then
'            MsgBox "Lengkapi dulu data Penjamin Kelompok Pasien " & vbNewLine & "" & dcKelompokPasien.Text & "", vbExclamation, "Validasi"
'            dcKelompokPasien.SetFocus
'            Exit Sub
'        End If
'        If dbRst(0).value <> "2222222222" And typAsuransi.blnSuksesAsuransi = False Then
'            Call cmdAsuransiP_Click
'            Call SubLoadAsuransi
'        Else
''            Call subTampilRegistrasiRI
'            If CheckInstalasiRawatInap(dcInstalasi.BoundText) = True Then
'                dcCaraMasukRI.SetFocus
'                dcDokter.SetFocus
'            Else
''                cmdSimpan.SetFocus
'                dcDokter.SetFocus
'            End If
'        End If
'    End If
'Exit Sub
'errLoad:
End Sub

'KEHED
Private Sub subLoadDataDokter()

    Set rs = Nothing
'    strSQL = "select KdDokter,NamaLengkap from V_JadwalPraktekBulanan" & _
'    " where KdRuangan = '" & dcRuangan.BoundText & "' and TglMasukPraktek BETWEEN '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd 00:00:00") & "' and '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "'"
    strSQL = "select KdDokter,NamaLengkap from V_JadwalPraktekBulanan" & _
    " where KdRuangan = '" & dcRuangan.BoundText & "' and TglMasukPraktek = '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd") & "' and JamMulai >= '" & Format(dtpTglPendaftaran.value, "HH:mm:ss") & "' and JamSelesai <= '" & Format(dtpTglPendaftaran.value, "HH:mm:ss") & "'"
    Call msubDcSource(dcDokter, rs, strSQL)

    If rs.RecordCount = 0 Then
      dcDokter.Text = ""
    Else
      dcDokter.Text = rs.Fields("NamaLengkap").value
    End If
     
End Sub

Public Sub GetRuanganPelayanan()
On Error GoTo errLoad
Dim Gedung As String
    tempKode = dcRuangan.BoundText
    strSQL = "SELECT distinct RekamMedis_V_RuanganInstalasi.KdRuangan,RekamMedis_V_RuanganInstalasi.NamaRuangan " & _
             "FROM RekamMedis_V_RuanganInstalasi " & _
             "where KdRuangan = '" & mstrKdRuangan & "' " ' & _
             '"AND (SettingGlobal.Prefix = 'KdInstalasiHemodialisa' OR SettingGlobal.Prefix = 'KdInstalasiRawatJalan' OR SettingGlobal.Prefix = 'KdInstalasiRehabMedik')  AND ((convert(VARCHAR,getdate(),108)<= convert(varchar,JamTutup,108)  ) or JamBuka is null) " & Gedung
    Call msubDcSource(dcRuangan, rs, strSQL)
'    dcRuangan.BoundText = tempKode
    dcRuangan.BoundText = mstrKdRuangan
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Public Sub dcRuangan_KeyPress(KeyAscii As Integer)
On Error GoTo errLoad
    If KeyAscii = 13 Then
'      If pengirim = "Medifirst2000 - Pasien Baru" Then
'            strSQL = "SELECT KdRuangan,NamaRuangan FROM V_RuanganPemeriksaanRegistrasiPenunjang  WHERE  (NamaRuangan LIKE '%" & sendKdRuang & "%') "
'      Else
'       If dcRuangan.MatchedWithList = True Then dcRujukanRI.SetFocus
'        strSQL = "SELECT KdRuangan, NamaRuangan FROM V_RuanganPemeriksaanRegistrasiPenunjang  WHERE (KdDetailJenisJasaPelayanan = '" & dcKelasPelayanan.BoundText & "') AND (NamaRuangan LIKE '%" & dcRuangan.Text & "%') "
'      End If
        strSQL = "select distinct kdruangan, namaruangan from RekamMedis_V_RuanganInstalasi where KdRuangan = '" & mstrKdRuangan & "'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
            dcRujukanRI.Text = ""
            dcRujukanRI.SetFocus
        Exit Sub
        End If
        dcRuangan.BoundText = rs(0).value
        dcRuangan.Text = rs(1).value
        mstrKdRuanganPasien = dcRuangan.BoundText
        
        strSQLx = "select KdInstalasi from Ruangan where KdRuangan like '%" & dcRuangan.BoundText & "%'"
    mstrKdRuanganPasien = dcRuangan.BoundText
    Call msubRecFO(rsx, strSQLx)
    If rs.EOF = False Then
        dcInstalasi.BoundText = rsx(0).value
        tempKode = rsx(0).value
    End If
    Call CekJenisJasaPelayananRuangan(dcRuangan.Text)
    End If
    
Exit Sub
errLoad:
End Sub

Private Sub dcSubInstalasi_KeyPress(KeyAscii As Integer)
On Error GoTo errLoad
    If KeyAscii = 13 Then
        strSQL = "SELECT KdSubInstalasi, NamaSubInstalasi FROM V_SubInstalasiRuangan WHERE (KdRuangan = '" & dcRuangan.BoundText & "') AND (NamaSubInstalasi LIKE '%" & dcSubInstalasi.Text & "%') and StatusEnabled='1'"
        Call msubRecFO(dbRst, strSQL)
        If dbRst.EOF = True Then
        dcSubInstalasi.Text = ""
        Exit Sub
        End If
        dcSubInstalasi.BoundText = dbRst(0).value
        dcSubInstalasi.Text = dbRst(1).value
        dcRujukanRI.SetFocus
    End If
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcSubInstalasi_LostFocus()
On Error GoTo errLoad
Dim tempKode As String
    
'    tempKode = dcSubInstalasi.BoundText
'    Call msubDcSource(dcSubInstalasi, rs, "SELECT KdSubInstalasi, NamaSubInstalasi FROM V_SubInstalasiRuangan WHERE KdRuangan = '" & dcRuangan.BoundText & "' and StatusEnabled='1' ORDER BY NamaSubInstalasi")
'    If rs.EOF = False Then
'        tempKode = rs.Fields(0).value
'        dcSubInstalasi.BoundText = rs.Fields(0).value
'        dcSubInstalasi.Text = rs.Fields(1).value
'        dcSubInstalasi.BoundText = tempKode
'        dcRujukanRI.SetFocus
'    Else
'        dcSubInstalasi.Enabled = True
'        dcSubInstalasi.SetFocus
'    End If
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dgDokter_KeyPress(KeyAscii As Integer)

If dcInstalasi.BoundText <> "06" Or dcInstalasi.BoundText <> "41" Then
    cmdSimpan.SetFocus
Else
    chkPaket.SetFocus
End If

End Sub

Private Sub dtpTglPendaftaran_Change()
    dtpTglPendaftaran.MaxDate = Now
End Sub

Private Sub dtpTglPendaftaran_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 13 Then dcJenisKelas.SetFocus
'    If KeyCode = 13 Then dcInstalasi.SetFocus
   If KeyCode = 13 Then dcRuangan.SetFocus
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo hell
Dim strCtrlKey As String
Dim intTracer As String
    'deklarasi tombol control ditekan
    strCtrlKey = (Shift + vbCtrlMask)

Select Case KeyCode
'        Case vbKeyF1
        'Jarakal
        Case vbKeyF1
            'Jarakal
            If cmdSimpan.Enabled = True Then Exit Sub
            mstrNoPen = txtNoPendaftaran.Text
            mstrKdInstalasi = dcInstalasi.BoundText
            strNamaRuanganPeriksaLabel = dcRuangan.Text
            If dcKelompokPasien.Text <> "UMUM" Then Call PostingHutangPenjaminPasien_AU(mstrNoPen, "A")
            frm_cetak_label_viewer.Show
'            frm_cetak_label_viewer.Cetaklangsung
        Case vbKeyB
            If strCtrlKey = 4 Then
                Unload Me
               'Call cmdTutup_Click

                strPasien = "Baru"
                frmPasienBaru.Show
'                Unload Me
            End If
        Case vbKeyF2
            Unload Me
'            frmCariPasien.Show
            frmCariPasienNew.Show
        Case vbKeyJ
            If strCtrlKey = 4 Then
                Unload Me
                strPasien = "Lama"
                frmRegistrasiRJPenunjang.Show
            End If
'        Case vbKeyZ
'            If txtNoPendaftaran.Text = "" Then
'                MsgBox "Harus daftar terlebih dahulu", vbExclamation, "Validasi"
'                Exit Sub
'            End If
'            mstrNoPen = txtNoPendaftaran.Text
'            'If dcInstalasi.BoundText <> "03" Then Exit Sub
'            mstrNamaDokter = dcDokter.Text
'            frmCetakSuratKeterangan.Show
        Case vbKeyF8
            Call CetakBuktiPelayananIRJAkhususBPJS
            
        Case vbKeyF9
            If cmdSimpan.Enabled = True Then Exit Sub

            strSQL = "select *  from SettingGlobal where Prefix = 'KdKelompokPasienUmum'"

            Call msubRecFO(rsCek, strSQL)
            If rsCek.EOF = False Then
                If rsCek.Fields("Value").value <> dcKelompokPasien.BoundText Then
                    If mstrNoSJP = "" Then
                        MsgBox "No SJP kosong", vbExclamation, "Validasi"
                        Exit Sub
                    End If
                    strSQL = "Insert Into RecordCetakan values ('" & mstrNoPen & "','SJP')"
                    Call msubRecFO(rs5, strSQL)
                    mstrNoPen = txtNoPendaftaran.Text
                    mstrKdInstalasiPasien = dcInstalasi.BoundText
                    Call msubRecFO(rsCek, "SELECT * FROM dbo.PemakaianAsuransiCatatan WHERE NoPendaftaran = '" & mstrNoPen & "' AND KdInstalasi = '" & mstrKdInstalasiPasien & "'")
                    If rsCek.EOF = True Then MsgBox "SEP tidak ditemukan, silahkan cek kembali", vbExclamation: Exit Sub
                    frmViewerSJP.Show
                End If
            End If
        Case vbKeyF10
            If cmdSimpan.Enabled = True Then Exit Sub
                       
            Call msubRecFO(dbRst, "SELECT IdPenjamin FROM PenjaminKelompokPasien WHERE KdKelompokPasien = '" & dcKelompokPasien.BoundText & "'")
            If dbRst.EOF = False Then
                If dbRst(0).value = "0000000005" Then
                    mstrNoPen = txtNoPendaftaran.Text
                    strKdRuanganSJPRS = ""
                    strKdRuanganSJPRS = dcRuangan.BoundText
                    vLaporan = "view"
                    frmViewerSJPRS.Show
                End If
            End If

    End Select
    
    
    
Exit Sub
hell:
'msubPesanError
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub CetakBuktiPelayananIRJAkhususBPJS()
    Call msubRecFO(rs, "select idPenjamin from PasienDaftar where NoPendaftaran = '" & mstrNoPen & "'")
    If rs(0) = "0000000001" Then
        tempNoCM = frmRegistrasiRJPenunjang.txtNoCM.Text
        tempNoAntrian = frmRegistrasiRJPenunjang.txtKdAntrian.Text
        tempTglMasuk = Format(frmRegistrasiRJPenunjang.dtpTglPendaftaran.value, "yyyy-MM-dd HH:mm:ss")
        strCetak = "cetak"
        
        frmSuratBuktiPelayananRawatJalan.Show
        frmSuratBuktiPelayananRawatJalan.tutup
    Else
        MsgBox "Hanya Untuk Pasien BPJS Kesehatan"
    End If
End Sub

Private Sub Form_Load()
On Error Resume Next
'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    blnKG_A = True
    blnKG_VisibleRegRJ = True
    dtpTglPendaftaran.value = Now
'    cmdCetakLengkap.Enabled = False
    ' untuk mendapatkan jumlah panjang NoCM pada setting global
    strSQL = "Select value from SettingGlobal where Prefix = 'LenNoCM'"
    Call msubRecFO(rs, strSQL)
    If rs.EOF = False Then
        strBanyakNoCM = rs(0).value
    End If
    
    txtNoCM.MaxLength = strBanyakNoCM
    
    flagJikaPasienSudahRujukan = False
    strSQLinst = ""
    If mstrKdRuangan = strKdRuanganRekamMedis Then ' untuk ruangan rekam Medis
        strSQLinst = "SELECT DISTINCT KdInstalasi,NamaInstalasi FROM V_KelasPelayanan"
    ElseIf mstrKdRuangan = StrKdRuanganRegistrasiRJ Then ' untuk ruangan registrasi RJ
        strSQLinst = "SELECT DISTINCT KdInstalasi,NamaInstalasi FROM Instalasi where KdInstalasi in('06','01','22','02','09')"
    ElseIf mstrKdRuangan = strKdRuanganRegistrasiRI Then ' untuk ruangan registrasi RI
        strSQLinst = "SELECT DISTINCT KdInstalasi,NamaInstalasi FROM Instalasi where KdInstalasi in('08','09') "
    Else
        strSQLinst = "SELECT DISTINCT KdInstalasi,NamaInstalasi FROM V_KelasPelayanan where kdruangan = " & mstrKdRuangan & ""
    End If
    Call msubDcSource(dcInstalasi, rsint, strSQLinst)
    
    strRegistrasi = "RJ"
'    If mblnCariPasien = True Then frmCariPasien.Enabled = False
    If mblnCariPasien = True Then frmCariPasienNew.Enabled = False
    Call subDcSource
'    Call subTampilRegistrasiRI
    If bolAntrian = True Then
        txtKdAntrian.Enabled = True
    Else
        txtKdAntrian.Enabled = False
    End If
    dcKelompokPasien.BoundText = "01"
    txtKdAntrian.Text = strnoAntrianPasien
     
    strSQL5 = "SELECT top 1 KdDetailJenisJasaPelayanan FROM DetailJenisJasaPelayanan where StatusEnabled='1'"
    Call msubRecFO(rsE, strSQL5)
    tempKdDetailJenisJasaPelayanan = rsE("KdDetailJenisJasaPelayanan")
    
    strSQL = "SELECT KdDetailJenisJasaPelayanan, DetailJenisJasaPelayanan FROM DetailJenisJasaPelayanan where kddetailjenisjasapelayanan = '04' and StatusEnabled='1'"
    Call msubDcSource(dcKelasPelayanan, rs, strSQL)
    dcKelasPelayanan.BoundText = "04"
    dcKelompokPasien.BoundText = "01"
    Call dcRuangan_KeyPress(13)
    dcDokter.BoundText = mstrIdDokter
    IsFormActive = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
'    If mblnCariPasien = True Then frmCariPasien.Enabled = True
    If mblnCariPasien = True Then frmCariPasienNew.Enabled = True
    If cmdSimpan.Enabled = True And txtNamaPasien.Text <> "" Then
        If MsgBox("Simpan Data Registrasi Pasien ", vbQuestion + vbYesNo, "Konfirmasi") = vbYes Then
            Call cmdSimpan_Click
            Exit Sub
        End If
    End If
   blnKG_A = False
   blnKG_B = False
   blnKG_VisibleRegRJ = False
   If bolmunculantrian = True Then
    frmCariPasienNew2.Show
    frmCariPasienNew2.Left = frmDaftarAntrianRegistrasi_NEW.Width
    frmCariPasienNew2.Top = 0
   End If
   MstrKdRuanganAntrian = ""
   IsFormActive = False
End Sub

Private Sub subLoadDokter()
On Error GoTo Gabril

'<<<<<<< .mine
txtHari.Text = Format(dtpTglPendaftaran, "DDDD")
strHari = txtHari.Text
    strSQL = "SELECT KdDokter,NamaLengkap FROM V_JadwalPraktekDokter  where NamaRuangan='" & dcRuangan.Text & "' " & _
             "and hari ='" & strHari & "'"

'txtHari.Text = Format(dtpTglPendaftaran, "DDDD")
'strhari = txtHari.Text
'    strSQL = "SELECT KdDokter,NamaLengkap FROM V_JadwalPraktekDokter  where NamaRuangan='" & dcRuangan.Text & "' " & _
'>>>>>>> .r70
   
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    intJmlDokter = rs.RecordCount
If Not rs.EOF Then
    dcDokter.BoundText = rs.Fields(0).value
    dcDokter.Text = rs.Fields(1).value
    mstrKdDokter = rs.Fields(0).value

Else
    If dcInstalasi.BoundText <> "02" Then
        dcDokter.SetFocus
    Else
        MsgBox "Tidak ada dokter yang prakter di hari, ruangan, dan poli yang dipilih", vbInformation, "Jadwal Praktek Dokter"
        dcDokter.Text = ""
        dcDokter.SetFocus
    End If
End If
Exit Sub
Gabril:
    Call msubPesanError
End Sub
Private Sub dcDokter_GotFocus()
On Error GoTo Gabril
 'chandra 27 02 2014
    ' untuk handle dokter lab penunjang
        Dim strSQL2 As String
        Dim hari As String
        Dim dayOfWeek  As Integer
        dayOfWeek = Weekday(Now)
        

        
        
        If (dayOfWeek = DayConstants.mvwMonday) Then
            hari = "SENIN"
        ElseIf (dayOfWeek = DayConstants.mvwTuesday) Then
            hari = "SELASA"
        ElseIf (dayOfWeek = DayConstants.mvwWednesday) Then
            hari = "RABU"
        ElseIf (dayOfWeek = DayConstants.mvwThursday) Then
            hari = "KAMIS"
        ElseIf (dayOfWeek = DayConstants.mvwSaturday) Then
            hari = "SABTU"
        ElseIf (dayOfWeek = DayConstants.mvwSunday) Then
            hari = "MINGGU"
        ElseIf (dayOfWeek = DayConstants.mvwFriday) Then
            hari = "JUMAT"
        End If
        
       
'       strSQL = "select Distinct KdDokter,NamaLengkap from V_JadwalPraktekBulanan" & _
'                " where KdRuangan = '" & dcRuangan.BoundText & "' and Hari='" & hari & "' and kdDokter not in (select idPegawai from JadwalLiburDokter where " & _
'                " TglMulai <= '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd 00:00:00") & "' and TglSelesai >= '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "')"
                
        strSQL = "select Distinct KdDokter,NamaLengkap from V_JadwalPraktekBulanan_NEW" & _
                 " where KdRuangan = '" & dcRuangan.BoundText & "' and Hari='" & hari & "' and kdDokter not in (select idPegawai from JadwalLiburDokter where " & _
                 " TglMulai <= '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd 00:00:00") & "' and TglSelesai >= '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "')"
       
        Call msubDcSource(dcDokter, rsCek, strSQL)
        
        strSQL2 = "SELECT     Ruangan.KdInstalasi FROM  Ruangan INNER JOIN  SettingGlobal ON Ruangan.KdInstalasi = SettingGlobal.Value where SettingGlobal.Prefix= 'KdInstalasiLaboratorium' and Ruangan.KdRuangan='" & dcRuangan.BoundText & "'"
        Call msubRecFO(rs, strSQL2)
        ' cek jika laboratory
        If (Not rs.EOF) Then
            strSQL = "select idPegawai as KodeDokter, NamaLengkap as NamaDokter from V_DokterPenanggungJawabLaboratorium Where KdRuanganKerja='" & dcRuangan.BoundText & "'"
            Set rs = Nothing
            Call msubDcSource(dcDokter, rs, strSQL)
        Else
            strSQL2 = "SELECT     Ruangan.KdInstalasi FROM  Ruangan INNER JOIN  SettingGlobal ON Ruangan.KdInstalasi = SettingGlobal.Value where SettingGlobal.Prefix= 'KdInstalasiRadiology' and Ruangan.KdRuangan='" & dcRuangan.BoundText & "'"
            Set rs = Nothing
            Call msubRecFO(rs, strSQL2)
            ' jika radiology
            If (Not rs.EOF) Then
                strSQL = "select idPegawai as KodeDokter, NamaLengkap as NamaDokter from datapegawai where idPegawai='2222222222'"
                Set rs = Nothing
                Call msubDcSource(dcDokter, rs, strSQL)
            End If
        End If
        
        
        
        If rs.RecordCount = 0 Then
        
            dcDokter.BoundText = ""
            dcDokter.Text = ""
        
        Else
        
            dcDokter.BoundText = rs.Fields(0).value
            dcDokter.Text = rs.Fields(1).value
            
            mstrKdDokter = rs.Fields(0).value
        
        End If
 
Exit Sub
Gabril:
    Call msubPesanError
'    Resume 0
End Sub

'Private Sub dcDokter_KeyPress(KeyAscii As Integer)
'On Error GoTo gabril
'    If dcRuangan.BoundText = TempKdRuanganPoliMCU Or dcRuangan.BoundText = TempKdRuanganPoliRehapMedik Or dcRuangan.BoundText = TempKdRuanganPoliUmum Then
'        chkPaket.Enabled = True
'        chkPaket.SetFocus
'    Else
'        chkPaket.Enabled = False
'        chkPaket.value = 0
'        dcPaket.Text = ""
'        cmdSimpan.SetFocus
'    End If
'        If KeyAscii = 39 Then KeyAscii = 0
'        If KeyAscii = 27 Then
'        End If
'Exit Sub
'gabril:
'End Sub
Private Sub txtKdAntrian_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNoCM.SetFocus
End Sub

Private Sub hgPelayanan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdSimpan.SetFocus
End Sub
Private Sub txtKdAntrian_LostFocus()
On Error Resume Next
    If Update_AntrianPasienRegistrasi(txtKdAntrian.Text, 0, 0, 0, 0, 0, "PROSES") = False Then Exit Sub
Exit Sub
End Sub

Private Sub meRTRWPJ_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtKodePos.SetFocus
    If KeyCode = 39 Then KeyCode = 0
    Call SetKeyPressToNumber(KeyCode)
End Sub
    
Private Sub meRTRWPJ_KeyPress(KeyCode As Integer)
    If KeyCode = 13 Then txtKodePos.SetFocus
End Sub

Private Sub optTidak_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then chkDiriSendiri.SetFocus
End Sub

Private Sub optYa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then chkDiriSendiri.SetFocus
End Sub

Private Sub txtAlamatRI_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dcPropinsiPJ.SetFocus
End Sub

Private Sub txtKodePos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtTlpRI.SetFocus
    Call SetKeyPressToNumber(KeyCode)
End Sub

Private Sub txtKodePos_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then txtTlpRI.SetFocus
End Sub

Private Sub txtMaks_KeyPress(KeyAscii As Integer)
Call SetKeyPressToNumber(KeyAscii)
If KeyAscii = 13 Then
    cmdSimpan.SetFocus
End If
End Sub

Private Sub txtNamaRI_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dcHubungan.SetFocus
    Call SetKeyPressToChar(KeyCode)
End Sub

Private Sub txtNoCM_Change()
    If MstrKdRuanganAntrian = "" Then
        If Len(txtNoCM.Text) = 8 Then
            Call TxtNoCM_KeyPress(13)
        End If
    End If
End Sub

Public Sub TxtNoCM_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        strSQL = "SELECT NoCM, Title + ' ' + [Nama Lengkap] AS NamaPasien FROM V_CariPasien WHERE ([No. CM] = '" & txtNoCM.Text & "' )"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = False Then
            If dcRuangan.BoundText <> mstrKdRuanganResumeMedik And dcRuangan.BoundText <> mstrKdRuanganVisum Then Call subClearData
            Call CariData
            'If txtNoCM.Text <> "" Then dcJenisKelas.SetFocus
            If txtNoCM.Text <> "" Then dtpTglPendaftaran.SetFocus
            
        Else
            If dcRuangan.BoundText <> mstrKdRuanganResumeMedik And dcRuangan.BoundText <> mstrKdRuanganVisum Then Call subClearData
            txtNamaPasien.Enabled = True
            cboJK.Enabled = True
            txtThn.Enabled = True
            txtBln.Enabled = True
            txtHr.Enabled = True
            chkDetailPasien.Enabled = True
            txtNamaPasien.SetFocus
        End If
        
'        dimatikan untuk codingan yang mengecek status pasien, karna jika database kosong database akan baru
'        '=======tambahan untuk validasi dmk
'        strSQL = "select * from pasiendaftar where nocm='" & mstrNoCM & "'"
'        Call msubRecFO(rsb, strSQL)
'        If rsb.EOF = True Then
'            strPasien = "Baru"
'        Else
'            strPasien = "Lama"
'        End If
        If InStr(txtNamaPasien.Text, "Tidak Digunakan") <> 0 Then
            If InStr(txtNamaPasien.Text, "Migrasi") <> 0 Then
                Call msubRecFO(rs, "SELECT * FROM dbo.HistoryMigrasiRM WHERE NoRMLama = '" & txtNoCM.Text & "'")
                If rs.EOF = False Then
                    MsgBox "Pasien tersebut di migrasi ke No. RM: " & rs("NoRMBaru").value, vbExclamation
                Else
                    MsgBox "Pasien tersebut di migrasi ke No. RM lain", vbExclamation
                End If
            Else
                MsgBox "Pasien tersebut tidak dapat digunakan", vbExclamation
            End If
            Call subClearData
        End If
    End If
    If KeyAscii = vbKeyBack Then Exit Sub
    If KeyAscii = 13 Then Exit Sub
'    Call SetKeyPressToNumber(KeyAscii)
'    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    
    'diganti karena nocm di malinau pakai - dadan 01062017
    If KeyAscii < 45 Or KeyAscii > 57 Then KeyAscii = 0

    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub

End Sub

Private Sub txtNoPendaftaran_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

'untuk enable/disable button reg
Private Sub subEnableButtonReg(blnStatus As Boolean)
    cmdRujukan.Enabled = blnStatus
    cmdAsuransiP.Enabled = blnStatus
    cmdSimpan.Enabled = Not blnStatus
    dtpTglPendaftaran.Enabled = Not blnStatus
    dcInstalasi.Enabled = Not blnStatus
    dcRuangan.Enabled = Not blnStatus
    dcSubInstalasi.Enabled = Not blnStatus
    dcRujukanRI.Enabled = Not blnStatus
    dcKelompokPasien.Enabled = Not blnStatus
    dcKelas.Enabled = Not blnStatus
    dcJenisKelas.Enabled = Not blnStatus
End Sub
Private Sub sp_KonsulTemp(ByVal adoCommand As ADODB.Command)
 Set adoCommand = New ADODB.Command
 
    MousePointer = vbHourglass
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("NamaPasien", adVarChar, adParamInput, 100, txtNamaPasien.Text)
        If cboJK.Text = "Laki-laki" Then
            strJK = "L"
        Else
            strJK = "P"
        End If
        .Parameters.Append .CreateParameter("JenisKelamin", adChar, adParamInput, 1, strJK)
        .Parameters.Append .CreateParameter("KdInstalasi", adChar, adParamInput, 2, dcInstalasi.BoundText)
        
        .ActiveConnection = dbConn
        .CommandText = "Add_KonsulTemp"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam Loading Data", vbCritical, "Validasi"
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    MousePointer = vbDefault
Exit Sub
End Sub

Private Sub sp_PasienDaftarPaketPelayananTM(ByVal adoCommand As ADODB.Command)
On Error GoTo errLoad
 Set adoCommand = New ADODB.Command
 
    MousePointer = vbHourglass
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdPaket", adVarChar, adParamInput, 3, dcPaket.BoundText)
        .Parameters.Append .CreateParameter("QtyMax", adTinyInt, adParamInput, 1, txtMaks.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        
        .ActiveConnection = dbConn
        .CommandText = "Add_PasienDaftarPaketPelayananTM"
        .CommandType = adCmdStoredProc
'        .CommandTimeout = 120
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam proses Data", vbCritical, "Validasi"
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    MousePointer = vbDefault
Exit Sub
errLoad:
    Call msubPesanError
End Sub

'Store procedure untuk mengisi registrasi pasien RI
Private Sub sp_RegistrasiPasienRI(ByVal adoCommand As ADODB.Command)
 Set adoCommand = New ADODB.Command
 
    MousePointer = vbHourglass
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelas.BoundText) ' dcKelasKamarRI.BoundText)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("KdCaraMasuk", adChar, adParamInput, 2, dcCaraMasukRI.BoundText)
        .Parameters.Append .CreateParameter("KdRujukanAsal", adChar, adParamInput, 2, dcRujukanRI.BoundText)
        .Parameters.Append .CreateParameter("NamaPJ", adVarChar, adParamInput, 20, txtNamaRI.Text)
        .Parameters.Append .CreateParameter("PekerjaanPJ", adVarChar, adParamInput, 30, dcPekerjaanPJ.Text)
        .Parameters.Append .CreateParameter("Hubungan", adChar, adParamInput, 2, IIf(dcHubungan.BoundText = "", Null, dcHubungan.BoundText))
        .Parameters.Append .CreateParameter("AlamatPJ", adVarChar, adParamInput, 50, IIf(txtAlamatRI.Text = "", Null, txtAlamatRI.Text))
        .Parameters.Append .CreateParameter("PropinsiPJ", adVarChar, adParamInput, 25, IIf(dcPropinsiPJ.Text = "", Null, dcPropinsiPJ.Text))
        .Parameters.Append .CreateParameter("KotaPJ", adVarChar, adParamInput, 25, IIf(dcKotaPJ.Text = "", Null, dcKotaPJ.Text))
        .Parameters.Append .CreateParameter("KecamatanPJ", adVarChar, adParamInput, 25, IIf(dcKecamatanPJ.Text = "", Null, dcKecamatanPJ.Text))
        .Parameters.Append .CreateParameter("KelurahanPJ", adVarChar, adParamInput, 25, IIf(dcKelurahanPJ.Text = "", Null, dcKelurahanPJ.Text))
        .Parameters.Append .CreateParameter("RTRWPJ", adVarChar, adParamInput, 25, IIf(meRTRWPJ.Text = "", Null, meRTRWPJ.Text))
        .Parameters.Append .CreateParameter("KodePosPJ", adVarChar, adParamInput, 25, IIf(meRTRWPJ.Text = "", Null, txtKodePos.Text))
        .Parameters.Append .CreateParameter("TeleponPJ", adVarChar, adParamInput, 20, IIf(Len(Trim(txtTlpRI.Text)) = 0, Null, Trim(txtTlpRI.Text)))
        
        .ActiveConnection = dbConn
        .CommandText = "Add_RegistrasiPasienRI"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan registrasi RI", vbCritical, "Validasi"
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    MousePointer = vbDefault
    Exit Sub
End Sub

'Store procedure untuk mengisi pasien masuk RI
Private Sub sp_PasienMasukKamar(ByVal adoCommand As ADODB.Command)
    Set adoCommand = New ADODB.Command
    
    MousePointer = vbHourglass
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelasKamarRI.BoundText)
        .Parameters.Append .CreateParameter("KdKamar", adChar, adParamInput, 4, dcNoKamarRI.BoundText)
        .Parameters.Append .CreateParameter("NoBed", adChar, adParamInput, 2, dcNoBedRI.BoundText)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelas.BoundText)
        
        .Parameters.Append .CreateParameter("OutputNoPakai", adChar, adParamOutput, 10, Null)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strIDPegawai)
        .Parameters.Append .CreateParameter("KdCaraMasuk", adChar, adParamInput, 2, dcCaraMasukRI.BoundText)
        .Parameters.Append .CreateParameter("KdRuanganAsal", adChar, adParamInput, 3, Null)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 2, IIf(optTidak.value = True, "MA", "RG"))
        
        .ActiveConnection = dbConn
        .CommandText = "Add_PasienMasukKamar"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam proses pasien masuk kamar", vbCritical, "Validasi"
        Else
            txtNoPakai.Text = .Parameters("OutputNoPakai").value
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    MousePointer = vbDefault
    Exit Sub
End Sub

'Store procedure untuk mengisi registrasi pasien
Private Sub sp_RegistrasiAll(ByVal adoCommand As ADODB.Command)

On Error GoTo error

Dim strLokal As String
    Set adoCommand = New ADODB.Command
    StrKelasPenunjang = ""
    TempKodeKelas = ""

    MousePointer = vbHourglass
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
         If TempKodeKelas = "" Then
        '.Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelas.BoundText)
        ' Else
        '.Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, TempKodeKelas)
            If dcRuangan.BoundText = TempKdRuanganPoliMCU Then
                If dcKelasPelayanan.BoundText = "01" Then
                    GoTo mapping
                Else
                    strSQL1 = "SELECT Value as kdkelas FROM SettingGlobal where Prefix='KdKelasEksekutif'"
                    Call msubRecFO(rs1, strSQL1)
                End If
            Else
mapping:
                strSQL1 = "Select top 1 * from KelasRuangan where KdRuangan = '" & dcRuangan.BoundText & "'"
                Call msubRecFO(rs1, strSQL1)
            End If
            If rs1.EOF = False Then
                StrKelasPenunjang = rs1("KdKelas")
                TempKodeKelas = rs1("KdKelas")
                .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, StrKelasPenunjang)
            Else
                strSQL = "SELECT Value FROM SettingGlobal where Prefix='KdKelasDefaultRegistrasi'"
                Call msubRecFO(rs, strSQL)
                StrKelasPenunjang = rs("value")
                TempKodeKelas = rs("value")
                .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, StrKelasPenunjang)
            End If
        Else
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelas.BoundText)
        End If
        .Parameters.Append .CreateParameter("KdKelompokPasien", adChar, adParamInput, 2, strKdKelompokPasien)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, noidpegawai)
        .Parameters.Append .CreateParameter("OutputNoPendaftaran", adChar, adParamOutput, 10, Null)
        If txtFormPengirim = "frmDaftarReservasiPasien" Then
            .Parameters.Append .CreateParameter("OutputNoAntrian", adChar, adParamOutput, 3, strnoAntrianPasien)
        Else
            .Parameters.Append .CreateParameter("OutputNoAntrian", adChar, adParamOutput, 3, Null)
        End If
        .Parameters.Append .CreateParameter("KdDetailJenisJasaPelayanan", adChar, adParamInput, 2, dcKelasPelayanan.BoundText)
        .Parameters.Append .CreateParameter("KdPaket", adVarChar, adParamInput, 3, Null)
        .Parameters.Append .CreateParameter("KdRujukanAsal", adChar, adParamInput, 2, dcRujukanRI.BoundText)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, IIf(dcDokter.BoundText = "", Null, dcDokter.BoundText))
'         .Parameters.Append .CreateParameter("KdJenisPoliklinik", adChar, adParamInput, 2, IIf((CboNamaPoli.BoundText = ""), CboNamaPoli.BoundText, CboNamaPoli.BoundText))

        .ActiveConnection = dbConn
        .CommandText = "Add_RegistrasiPasienMRS"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
        
'        dbConn.BeginTrans
        .Execute
'        dbConn.RollbackTrans
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Pendaftaran Pasien..", vbCritical, "Validasi"
        Else
            If Not IsNull(.Parameters("OutputNoPendaftaran").value) Then mstrNoPen = .Parameters("OutputNoPendaftaran").value
            If Not IsNull(.Parameters("OutputNoAntrian").value) Then strNoAntrian = .Parameters("OutputNoAntrian").value
            txtKdAntrian.Text = strNoAntrian
            txtNoPendaftaran.Text = mstrNoPen
            If Len(mstrNoPen) = 0 Then
                strLokal = "SELECT NoPendaftaran, NoAntrian from PasienMasukRumahSakit where kdRuangan = '" & dcRuangan.BoundText & "' and tglMasuk = '" & Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss") & "' and NoCM = '" & Trim(txtNoCM.Text) & "' and idUser = '" & noidpegawai & "'"
                Call msubRecFO(rs, strLokal)
                If rs.RecordCount > 0 Then
                    mstrNoPen = rs("NoPendaftaran").value
                    strNoAntrian = rs("NoAntrian").value
                Else
                    MsgBox "Gagal mendaftarkan pasien", vbCritical
                End If
            End If
'            If txtFormPengirim.Text = "frmDaftarReservasiPasien" Then
'                strLokal = "Select NoAntrian From ReservasiPasien where KdRuangan='" & dcRuangan.BoundText & "' and year(tglMasuk) = '" & Format(dtpTglPendaftaran.value, "yyyy") & "' and month(tglMasuk) = '" & Format(dtpTglPendaftaran.value, "MM") & "' and day(tglMasuk) = '" & Format(dtpTglPendaftaran.value, "dd") & "' and NoCM = '" & Trim(txtNoCM.Text) & "' and Noreservasi = '" & frmDaftarReservasiPasien.dgDaftarReservasiPasien.Columns("NoReservasi") & "' and StatusDaftar='T'"
'                Call msubRecFO(rs, strLokal)
'                dbConn.Execute "Update PasienMasukRumahSakit Set NoAntrian='" & rs(0).value & "' Where NoPendaftaran = '" & mstrNoPen & "' and NoCM='" & txtNoCM.Text & "'"
'                strNoAntrian = rs(0).value
'                txtKdAntrian.Text = strNoAntrian
'            End If
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    MousePointer = vbDefault
    Exit Sub
    
error:
    Call msubPesanError
'    Resume 0
End Sub

'Store procedure untuk mengisi pelayanan otomatis
Private Function sp_PelayananOtomatis() As Boolean
On Error GoTo errLoad
    sp_PelayananOtomatis = True
    
    Set dbcmd = New ADODB.Command
    
    MousePointer = vbDefault
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        If CheckInstalasiRawatInap(dcInstalasi.BoundText) = False And dcInstalasi.BoundText <> "08" Then
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, Null)
        Else
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, dcKelasKamarRI.BoundText)
        End If
        
       ' If TempKodeKelas = "" Then
         
        strSQL = "SELECT Ruangan.KdRuangan, Ruangan.NamaRuangan, Instalasi.KdInstalasi, Instalasi.NamaInstalasi" & _
                 " FROM Ruangan INNER JOIN Instalasi ON Ruangan.KdInstalasi = Instalasi.KdInstalasi" & _
                 " WHERE (Ruangan.KdRuangan = '" & dcRuangan.BoundText & "' )"
'        Call msubDcSource(dcRuangan, rs, strSQL)
        Call msubRecFO(rs, strSQL)
        
        If rs(2).value = "02" Or rs(2).value = "06" Then
            
            If dcRuangan.BoundText = TempKdRuanganPoliMCU Then
                If dcKelasPelayanan.BoundText = "01" Then
                    GoTo mapping
                Else
                    strSQL1 = "SELECT Value as kdkelas FROM SettingGlobal where Prefix='KdKelasEksekutif'"
                    Call msubRecFO(rs1, strSQL1)
                End If
            Else
mapping:
                strSQL1 = "Select top 1 * from KelasRuangan where KdRuangan = '" & dcRuangan.BoundText & "'"
                Call msubRecFO(rs1, strSQL1)
            End If
            
            If rs1.EOF = False Then
                StrKelasPenunjang = rs1("KdKelas")
                TempKodeKelas = rs1("KdKelas")
                .Parameters.Append .CreateParameter("KdKelasPel", adChar, adParamInput, 2, StrKelasPenunjang)
            Else
                strSQL = "SELECT Value FROM SettingGlobal where Prefix='KdKelasDefaultRegistrasi'"
                Call msubRecFO(rs, strSQL)
                StrKelasPenunjang = rs("value")
                TempKodeKelas = rs("value")
                .Parameters.Append .CreateParameter("KdKelasPel", adChar, adParamInput, 2, StrKelasPenunjang)
            End If

        Else
            .Parameters.Append .CreateParameter("KdKelasPel", adChar, adParamInput, 2, TempKodeKelas)
        End If
          '  End If
        
        If CheckInstalasiRawatInap(dcInstalasi.BoundText) = False Then
            .Parameters.Append .CreateParameter("NoLab_Rad", adChar, adParamInput, 10, Null)
        Else
            .Parameters.Append .CreateParameter("NoLab_Rad", adChar, adParamInput, 10, txtNoPakai.Text)
        End If
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strIDPegawaiAktif)
        
        
        
        If CheckInstalasiRawatInap(dcInstalasi.BoundText) = False Then
            '.Parameters.Append .CreateParameter("Status", adChar, adParamInput, 2, "AL"
            If strPasien = "Lama" Then
                .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 2, "LM")
            Else
                .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 2, "BR")
            End If
        Else
            .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 2, IIf(optTidak.value = True, "MA", "RG"))
        End If
                
        .ActiveConnection = dbConn
        .CommandText = "Add_BiayaPelayananOtomatisNewMalinau"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
'        dbConn.BeginTrans
        .Execute
'        dbConn.RollbackTrans
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            sp_PelayananOtomatis = False
            MsgBox "Ada kesalahan proses penyimpanan data biaya otomatis", vbCritical, "Validasi"
            GoTo errLoad
        Else
            Call Add_HistoryLoginActivity("Add_BiayaPelayananOtomatisNewMalinau")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    MousePointer = vbDefault
    Exit Function

errLoad:
    sp_DelBiayaPelayananCek Trim(txtNoPendaftaran.Text)
    Exit Function
    Call msubPesanError("sp_PelayananOtomatis")
End Function

'Store procedure untuk menghapus biaya pelayanan pasien yang gagal disimpan
Private Sub sp_DelBiayaPelayananCek(varNoPendaftaran As String)
Dim adoCek As ADODB.Command
    Set adoCek = New ADODB.Command
    With adoCek
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.CEK_BiayaPelayananOTO"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Penghapusan Biaya Pelayanan Pasien", vbCritical, "Validasi"
        Else
'            MsgBox "Pemasukan Biaya Pelayanan Pasien sukses", vbExclamation, "Validasi"
            Call Add_HistoryLoginActivity("Delete_BiayaPelayanan")
        End If
        Call deleteADOCommandParameters(adoCek)
        Set adoCek = Nothing
    End With
    Exit Sub
End Sub

'Store procedure untuk mengisi asuransi pasien
Private Sub sp_AsuransiPasien(ByVal adoCommand As ADODB.Command)
On Error GoTo errLoad
Dim xrtSQL As String
    Set dbcmd = New ADODB.Command
    
    MousePointer = vbHourglass
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, typAsuransi.strIdPenjamin)
        .Parameters.Append .CreateParameter("IdAsuransi", adVarChar, adParamInput, 25, typAsuransi.strIdAsuransi)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, mstrNoCM)
        .Parameters.Append .CreateParameter("KdHubKeluarga", adChar, adParamInput, 2, typAsuransi.strHubungan)
        .Parameters.Append .CreateParameter("NamaPeserta", adVarChar, adParamInput, 50, typAsuransi.strNamaPeserta)
        
        .Parameters.Append .CreateParameter("IDPeserta", adVarChar, adParamInput, 16, typAsuransi.strIdPeserta)
        .Parameters.Append .CreateParameter("KdGolongan", adChar, adParamInput, 2, IIf(Len(Trim(typAsuransi.strKdGolongan)) = 0, Null, Trim(typAsuransi.strKdGolongan)))
        .Parameters.Append .CreateParameter("TglLahir", adDate, adParamInput, , Format(typAsuransi.dTglLahir, "yyyy/MM/dd"))
        .Parameters.Append .CreateParameter("Alamat", adVarChar, adParamInput, 100, typAsuransi.strAlamat)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        
'        .Parameters.Append .CreateParameter("KdHubungan", adChar, adParamInput, 2, typAsuransi.strHubungan)
        If typAsuransi.strNoSJP <> "" Then
            .Parameters.Append .CreateParameter("NoSJP", adVarChar, adParamInput, 30, typAsuransi.strNoSJP)
        Else
            .Parameters.Append .CreateParameter("NoSJP", adVarChar, adParamInput, 30, Null)
        End If
        .Parameters.Append .CreateParameter("TglSJP", adDate, adParamInput, , Format(typAsuransi.dTglSJP, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("NoBP", adVarChar, adParamInput, 3, IIf(Len(Trim(typAsuransi.strNoBp)) = 0, Null, Trim(typAsuransi.strNoBp)))
        
        .Parameters.Append .CreateParameter("KunjunganKe", adInteger, adParamInput, , typAsuransi.intNoKunjungan)
        .Parameters.Append .CreateParameter("OutputNoSJP", adVarChar, adParamOutput, 30, Null)
        .Parameters.Append .CreateParameter("StatusNoSJP", adChar, adParamInput, 1, typAsuransi.strStatusNoSJP)
        .Parameters.Append .CreateParameter("AnakKe", adInteger, adParamInput, , typAsuransi.intAnakKe)
        .Parameters.Append .CreateParameter("UnitBagian", adVarChar, adParamInput, 50, IIf(Len(Trim(typAsuransi.strUnitBagian)) = 0, Null, Trim(typAsuransi.strUnitBagian)))
        
        .Parameters.Append .CreateParameter("KdPaket", adVarChar, adParamInput, 3, Null)
        .Parameters.Append .CreateParameter("NoRujukan", adVarChar, adParamInput, 30, typAsuransi.strNoRujukan)
        .Parameters.Append .CreateParameter("KdRujukanAsal", adChar, adParamInput, 2, typAsuransi.strKdRujukanAsal)
        .Parameters.Append .CreateParameter("DetailRujukanAsal", adVarChar, adParamInput, 100, typAsuransi.strDetailRujukanAsal)
        .Parameters.Append .CreateParameter("KdDetailRujukanAsal", adChar, adParamInput, 8, ppkRujukan)
        
        .Parameters.Append .CreateParameter("NamaPerujuk", adVarChar, adParamInput, 50, typAsuransi.strNamaPerujuk)
        .Parameters.Append .CreateParameter("TglDirujuk", adDate, adParamInput, , typAsuransi.dTglDirujuk)
        .Parameters.Append .CreateParameter("DiagnosaRujukan", adVarChar, adParamInput, 100, typAsuransi.strDiagnosaRujukan)
        '.Parameters.Append .CreateParameter("KdDiagnosa", adVarChar, adParamInput, 7, typAsuransi.strKdDiagnosa)
        .Parameters.Append .CreateParameter("KdDiagnosa", adVarChar, adParamInput, 7, Left(typAsuransi.strKdDiagnosa, 7))
        
        '###24-4-2008 by john ----'edit splakuk
        xrtSQL = "SELECT  KdinstitusiAsal, InstitusiAsal FROM InstitusiAsalPasien WHERE InstitusiAsal LIKE '" & typAsuransi.strPerusahaanPenjamin & "%' or KdInstitusiAsal LIKE '" & typAsuransi.strPerusahaanPenjamin & "' and StatusEnabled='1'"
        Call msubRecFO(rsx, xrtSQL)
        .Parameters.Append .CreateParameter("KdInstitusiAsal", adVarChar, adParamInput, 4, IIf(Len(Trim(rsx(0).value)) = 0, Null, Trim(rsx(0).value)))
        .Parameters.Append .CreateParameter("KdKelasDiTanggung", adChar, adParamInput, 2, typAsuransi.strKdKelasDitanggung)
        
        .ActiveConnection = dbConn
        .CommandText = "AU_AsuransiPasienJoinProgramAskes"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan Asuransi Pasien", vbCritical, "Validasi"
            mstrNoSJP = typAsuransi.strNoSJP
        Else
            mstrNoSJP = typAsuransi.strNoSJP
            Call Add_HistoryLoginActivity("AU_AsuransiPasienJoinProgramAskes")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    MousePointer = vbDefault
    Exit Sub
errLoad:
        Call msubPesanError("AU_AsuransiPasienCatatan" & " + " & mstrNoPen)
End Sub

'Store procedure untuk mengisi asuransi pasien SJP RS
Private Sub sp_AsuransiPasienSJPRS(ByVal adoCommand As ADODB.Command)
On Error GoTo spAsuransiSJPRS
    Dim xrtSQL As String
    Set dbcmd = New ADODB.Command

    MousePointer = vbHourglass
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, typAsuransi.strIdPenjamin)
        .Parameters.Append .CreateParameter("IdAsuransi", adVarChar, adParamInput, 25, typAsuransi.strIdAsuransi)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, mstrNoCM)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        
        .Parameters.Append .CreateParameter("TglSJP", adDate, adParamInput, , Format(typAsuransi.dTglSJP, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, dcRuangan.BoundText)
        
        xrtSQL = "SELECT  KdInstalasi FROM Ruangan WHERE KdRuangan = '" & dcRuangan.BoundText & "'"
        Call msubRecFO(rsx, xrtSQL)
        .Parameters.Append .CreateParameter("KdInstalasi", adChar, adParamInput, 2, IIf(Len(Trim(rsx(0).value)) = 0, Null, Trim(rsx(0).value)))
        
        .ActiveConnection = dbConn
        .CommandText = "AU_AsuransiPasienSJPRS"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 120
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan Asuransi Pasien", vbCritical, "Validasi"
'            mstrNoSJP = typAsuransi.strNoSJP
        Else
'            mstrNoSJP = typAsuransi.strNoSJP
            Call Add_HistoryLoginActivity("AU_AsuransiPasienSJPRS")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
    MousePointer = vbDefault
    Exit Sub
spAsuransiSJPRS:
    Call msubPesanError
End Sub

'untuk cek validasi
Private Function funcCekValidasi() As Boolean
    If txtNamaPasien.Text = "" Then
        MsgBox "Nama Pasien Harus Diisi", vbCritical, "Validasi"
        funcCekValidasi = False
        txtNoCM.SetFocus
        Exit Function
    End If
   ' If Periksa("datacombo", dcJenisKelas, "Jenis kelas pelayanan kosong") = False Then funcCekValidasi = False: Exit Function
    If Periksa("datacombo", dcRuangan, "Nama ruangan kosong") = False Then funcCekValidasi = False: Exit Function
    If Periksa("datacombo", dcRujukanRI, "Data rujukan kosong!") = False Then funcCekValidasi = False: Exit Function
    If Periksa("datacombo", dcKelompokPasien, "Jenis pasien kosong!") = False Then funcCekValidasi = False: Exit Function
'    If Periksa("datacombo", dcDokter, "Dokter wajib terisi") = False Then funcCekValidasi = False: Exit Function
    funcCekValidasi = True
End Function

'untuk membersihkan data pasien registrasi
Private Sub subClearData()
    txtNoPakai.Text = ""
    txtNoPendaftaran.Text = ""
    txtNamaPasien.Text = ""
    cboJK.Text = ""
    txtThn.Text = ""
    txtBln.Text = ""
    txtHr.Text = ""
    'dcHubungan.BoundText = ""
    dtpTglPendaftaran.MaxDate = #9/9/2999#
    dtpTglPendaftaran.value = Now
    dcInstalasi.Text = ""
    dcRuangan.Text = ""
    dcJenisKelas.Text = ""
    dcKelompokPasien.Text = ""
    dcKelas.Text = ""
    dcDokter.Text = ""
    txtKdAntrian.Text = ""
    dcRujukanRI.BoundText = ""
    'chkPaket.value = 0
End Sub

Private Sub subDcSource()
On Error GoTo errLoad
    Call msubDcSource(dcKelompokPasien, rs, "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' and kdKelompokPasien = '01'")
    Call msubDcSource(dcRuangan, rs, "select distinct kdruangan, namaruangan from RekamMedis_V_RuanganInstalasi where KdRuangan = '" & mstrKdRuangan & "'")
    Call msubDcSource(dcSubInstalasi, rs, "select KdSubInstalasi,KdSubInstalasi from SubInstalasiRuangan where KdRuangan = '" & mstrKdRuangan & "'")
    Call msubDcSource(dcDokter, rs, "select IdPegawai, NamaLengkap from DataPegawai where idpegawai='" & mstrIdDokter & "'")
    Call msubDcSource(dcRujukanRI, rs, "select kdrujukanasal, rujukanasal from v_rujukanpolikecantikan order by RujukanAsal")
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtThn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtBln.SetFocus
End Sub
Private Sub txtBln_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtHr.SetFocus
End Sub
Private Sub txtHr_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then dcJenisKelas.SetFocus
    If KeyAscii = 13 Then dtpTglPendaftaran.SetFocus
End Sub
Private Sub txtTlpRI_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdSimpan.SetFocus
    Call SetKeyPressToNumber(KeyCode)
End Sub

Private Function ValidasiPasien(DMK As String) As Boolean
ValidasiPasien = True
Call msubRecFO(rs, "SELECT Value , Keterangan FROM dbo.SettingGlobal WHERE Prefix = 'PasienBermasalah' AND Value LIKE '%" & DMK & "%'")
If rs.EOF = False Then
    MsgBox rs("Keterangan").value, vbCritical, "Pengolahan Data Elektronik"
    ValidasiPasien = False
End If
End Function

'untuk mengganti nocm on change
Public Sub CariData()
On Error GoTo errLoad

    If ValidasiPasien(txtNoCM.Text) = False Then Exit Sub
    
    If dcRuangan.BoundText <> mstrKdRuanganResumeMedik And dcRuangan.BoundText <> mstrKdRuanganVisum Then Call subClearData
    Call subEnableButtonReg(False)
    
    'Tambahan untuk validasi pasien yang masih ada hutang., 27042017 dadan
    strSQL1 = "Select SisaTagihan from V_DaftarPasienYgBayarKreditUntukYangBelumLunasAll WHERE NoCM='" & txtNoCM.Text & "'"
    Call msubRecFO(rs1, strSQL1)
    If rs1.EOF = False Then
        Call msubRecFO(rs2, "SELECT NoCM , MAX(TglPelunasan) AS TglPelunasan FROM dbo.DetailPenjaminSisaTagihanPasien INNER JOIN dbo.StrukPelayananPasien ON dbo.DetailPenjaminSisaTagihanPasien.NoStruk = dbo.StrukPelayananPasien.NoStruk WHERE NoCM = '" & txtNoCM.Text & "' GROUP BY NoCM")
        If rs2.EOF = False Then
            If CDate(Now) <= CDate(rs2("TglPelunasan").value) Then
                If MsgBox("Pasien tersebut masih memiliki piutang," & vbNewLine & vbNewLine & "Sisa Tagihan: " & FormatCurrency(rs1!SisaTagihan) & vbNewLine & "Tanggal Agunan: " & Format(rs2("TglPelunasan").value, "dd-MM-yyyy") & vbNewLine & vbNewLine & "Lanjutkan?", vbQuestion + vbYesNo, "Konfirmasi") = vbNo Then Exit Sub
                GoTo nX
            Else
                Call msubRecFO(rs3, "SELECT * FROM dbo.V_AcceptRegistrasi WHERE [NO. RM] = '" & txtNoCM.Text & "' AND CAST([TGL. ACC] AS DATE) = '" & Format(dtpTglPendaftaran.value, "yyyy-MM-dd") & "'")
                If rs3.EOF = True Then
                    MsgBox "Pasien tersebut masih memiliki piutang," & vbNewLine & vbNewLine & "Sisa Tagihan: " & FormatCurrency(rs1!SisaTagihan) & vbNewLine & "Tanggal Agunan: " & Format(rs2("TglPelunasan").value, "dd-MM-yyyy") & vbNewLine & vbNewLine & "Tanggal agunan sudah terlewat, silahkan konfirmasi ke kasir", vbExclamation, "Konfirmasi"
                    Exit Sub
                Else
                    If MsgBox("Pasien tersebut masih memiliki piutang " & FormatCurrency(rs1!SisaTagihan) & " dan sudah di accept oleh " & rs3("USER ACC").value & vbNewLine & vbNewLine & "Lanjutkan?", vbQuestion + vbYesNo, "Konfirmasi") = vbNo Then
                        Exit Sub
                    Else
                        GoTo nX
                    End If
                End If
            End If
        End If
'        MsgBox "Pasien tersebut masih memiliki piutang," & vbNewLine & vbNewLine & "Sisa Tagihan : " & FormatCurrency(rs1!SisaTagihan) & vbNewLine & "tanggal agunan: " & Format(rs2("TglPelunasan").value, "dd-MM-yyyy") & vbNewLine & vbNewLine & "Lanjutkan?  ", vbQuestion + vbYesNo, "Konfirmasi"
        MsgBox "Pasien tersebut masih memiliki piutang," & vbNewLine & vbNewLine & "Sisa Tagihan : " & FormatCurrency(rs1!SisaTagihan) & vbNewLine & "tanggal agunan: " & Format(rs2("TglPelunasan").value, "dd-MM-yyyy") & vbNewLine & vbNewLine & "Pasien diminta ke kasir terlebih dahulu ", vbInformation, "Informasi"
        Call subClearData
        If txtNoCM.Enabled = True Then txtNoCM.SetFocus
        Exit Sub
    End If
    
nX:
    If dcRuangan.BoundText <> mstrKdRuanganResumeMedik And dcRuangan.BoundText <> mstrKdRuanganVisum Then
        If blnKG_B = False Then
            'Tambahan untuk validasi pasien yang belum bayar dikasir., 27042017 dadan
'            strSQL1 = "SELECT SUM(TotalHarusDibayar) as TotalHarusDibayar " & _
'                    "FROM dbo.V_RincianTotalDetailBiayaPelayanan INNER JOIN " & _
'                    "dbo.PasienDaftar ON dbo.V_RincianTotalDetailBiayaPelayanan.NoPendaftaran = dbo.PasienDaftar.NoPendaftaran " & _
'                    "WHERE NoStruk Is NULL AND NoCM='" & txtNoCM.Text & "'"
'            Call msubRecFO(rs1, strSQL1)
'            If Not rs1!TotalHarusDibayar Then
'                If MsgBox("Pasien tersebut belum bayar di kasir," & vbNewLine & "Total Tagihan" & FormatCurrency(rs1!TotalHarusDibayar) & vbNewLine & "Lanjutkan", vbQuestion + vbYesNo, "Konfirmasi") = vbNo Then Exit Sub
'            End If
            If txtFormPengirim.Text <> "frmDaftarReservasiPasien" Then
                strSQL1 = "SELECT SUM(TotalBiaya - (TotalHutangPenjamin + TotalTanggunganRS + TotalPembebasan)) AS Biaya FROM V_HarusBayar WHERE (NoCM = '" & txtNoCM.Text & "') AND (TotalBiaya - (TotalHutangPenjamin + TotalTanggunganRS + TotalPembebasan) > 0)"
                Call msubRecFO(rs1, strSQL1)
                If rs1.RecordCount <> 0 Then
                    If IsNull(rs1("Biaya").value) = False Then
                        If CDbl(rs1("Biaya").value) > 0 Then
                            If MsgBox("Pasien tersebut belum bayar di kasir," & vbNewLine & "Total tagihan: " & FormatCurrency(rs1("Biaya").value) & vbNewLine & "Lanjutkan?", vbQuestion + vbYesNo, "Konfirmasi") = vbNo Then
                                txtNamaPasien.Text = "": cboJK.Text = "": txtThn.Text = "": txtBln.Text = "": txtHr.Text = ""
                                mstrNoCM = ""
                                chkDetailPasien.Enabled = False
                                cmdSimpan.Enabled = False
                                If txtNoCM.Enabled = True Then txtNoCM.SetFocus
                                Exit Sub
                            End If
                        End If
                    End If
                End If
            End If
        End If
    
        'cek pasien meninggal
        strSQL = "SELECT NoCM FROM PasienMeninggal WHERE (NoCM = '" & txtNoCM.Text & "')"
        Call msubRecFO(rs, strSQL)
        If Not rs.EOF Then
            MsgBox "Pasien tersebut sudah meninggal", vbExclamation, "Informasi"
            txtNamaPasien.Text = "": cboJK.Text = "": txtThn.Text = "": txtBln.Text = "": txtHr.Text = ""
            mstrNoCM = ""
            chkDetailPasien.Enabled = False
            cmdSimpan.Enabled = False
            If txtNoCM.Enabled = True Then txtNoCM.SetFocus
            Exit Sub
        End If
          
        'cek pasien igd
'        strSQL = "SELECT NoCM FROM V_DaftarPasienIGDAktif WHERE (NoCM = '" & txtNoCM.Text & "')"
        strSQL = "SELECT NoPendaftaran FROM dbo.RegistrasiIGD WHERE NoCM = '" & txtNoCM.Text & "' AND StatusPulang = 'T'"
        Call msubRecFO(rs, strSQL)
        If Not rs.EOF Then
            MsgBox "Pasien tersebut belum keluar dari IRD", vbExclamation, "Informasi"
            txtNamaPasien.Text = "": cboJK.Text = "": txtThn.Text = "": txtBln.Text = "": txtHr.Text = ""
            mstrNoCM = ""
            chkDetailPasien.Enabled = False
            cmdSimpan.Enabled = False
            If txtNoCM.Enabled = True Then txtNoCM.SetFocus
            Exit Sub
        End If
        
        'cek pasien ri
        strSQL = "SELECT dbo.RegistrasiRI.NoCM, dbo.Ruangan.NamaRuangan FROM dbo.RegistrasiRI INNER JOIN dbo.Ruangan ON dbo.RegistrasiRI.KdRuangan = dbo.Ruangan.KdRuangan WHERE (NoCM = '" & txtNoCM.Text & "') AND StatusPulang = 'T'"
        Call msubRecFO(rs, strSQL)
        If Not rs.EOF Then
            MsgBox "Pasien tersebut belum keluar dari Rawat Inap," & vbNewLine & "Ruangan " & rs("NamaRuangan") & " ", vbExclamation, "Informasi"
            txtNamaPasien.Text = "": cboJK.Text = "": txtThn.Text = "": txtBln.Text = "": txtHr.Text = ""
            mstrNoCM = ""
            chkDetailPasien.Enabled = False
            cmdSimpan.Enabled = False
            If txtNoCM.Enabled = True Then txtNoCM.SetFocus
            Exit Sub
        End If
    End If
    
    strSQL = "Select * from v_CariPasien WHERE [No. CM]='" & txtNoCM.Text & "'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount = 0 Then
        Set rs = Nothing
        txtNamaPasien.Text = "": cboJK.Text = "": txtThn.Text = "": txtBln.Text = "": txtHr.Text = ""
        mstrNoCM = ""
        chkDetailPasien.Enabled = False
        cmdSimpan.Enabled = False
        If txtNoCM.Enabled = True Then txtNoCM.SetFocus
        Exit Sub
    End If
    
    ' Cek Data Asuransi Pasien
    strSQL = "Select Top(1) * from V_DataPesertaAsuransi where NoCM = '" & txtNoCM.Text & "'"
    Call msubRecFO(rs1, strSQL)
    
    If rs1.EOF = False Then
        dcKelompokPasien.BoundText = rs1.Fields("KdKelompokPasien")
        dcKelompokPasien.Text = rs1.Fields("JenisPasien")
    End If
    
    mstrNoCM = txtNoCM.Text
    txtNamaPasien.Text = rs.Fields("Nama Lengkap").value
    If rs.Fields("JK").value = "P" Then
        cboJK.Text = "Perempuan"
    ElseIf rs.Fields("JK").value = "L" Then
        cboJK.Text = "Laki-laki"
    End If
    mstrNoTelepon = IIf(IsNull(rs("Telepon").value) = True, "", rs("Telepon").value)
    txtThn.Text = rs.Fields("UmurTahun").value
    txtBln.Text = rs.Fields("UmurBulan").value
    txtHr.Text = rs.Fields("UmurHari").value
    Set rs = Nothing
    chkDetailPasien.Enabled = True
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub subCetakLabelRegistrasi()
On Error GoTo errLoad
    Printer.Print strNNamaRS
    Printer.Print strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & " Telp. " & strNTeleponRS
    Printer.Print strWebsite & ", " & strEmail
    
    If (mstrKdInstalasi = "02") Or (mstrKdInstalasi = "11") Or (mstrKdInstalasi = "06") Then
        strSQL = "SELECT * from V_CetakLabelRegistrasiPasienMRS WHERE (NoPendaftaran) =('" & mstrNoPen & "')"
    Else
        strSQL = "SELECT * from V_CetakLabelRegistrasiPasienMRS WHERE (NoPendaftaran) =('" & mstrNoPen & "')"
    End If
    Call msubRecFO(rs, strSQL)
    
    Printer.Print "No. Pendaftaran"
    Printer.Print "No. CM"
    Printer.Print "Nama Pasien"
    Printer.Print "Jenis Kelamin"
    Printer.Print "Kelompok Pasien"
    Printer.Print "Jenis Kelas"
    Printer.Print "Ruangan Tujuan"
    Printer.Print "Lokasi Ruangan"
    Printer.Print "No. Ruangan"

    Printer.Print "No. Antrian"
    Printer.Print "------------------------------"

    strSQL = "SELECT MessageToDay FROM MasterDataPendukung"
    Call msubRecFO(rs, strSQL)
    Printer.Print IIf(IsNull(rs(0)), "", rs(0))
    Printer.Print "------------------------------"
    Printer.Print "User :"
    
    Printer.EndDoc
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Function sp_TempPrintKartu(Status As String, f_NoPendaftaran As String) As Boolean
On Error GoTo onError
    sp_TempPrintKartu = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, f_NoPendaftaran)
        .Parameters.Append .CreateParameter("TglPrintKartu", adDate, adParamInput, , Format(Now, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, Status)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.AUD_TempPrintKartu"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data", vbCritical, "Validasi"
            sp_TempPrintKartu = False
        Else
            Call Add_HistoryLoginActivity("AUD_TempPrintKartu")
        End If
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing
    
Exit Function
onError:
        Call msubPesanError
End Function

'-----------tambahan untuk BPJS------------
Private Sub SimpanNoTransaksi()

'If (Dir("C:\SDK\askes\result.tlb") <> "") Then
'    Dim context As Bpjs_V21.context
'    Set context = New context
'    Dim result As String
'    strSQL = "Select Value From SettingGlobal where Prefix In('ConsumerID','PasswordKey','KodeRS')"
'    Call msubRecFO(rs, strSQL)
'
'    If rs.EOF = False Then
'        context.ConsumerId = rs(0).value
'        rs.MoveNext
'        context.KodeRumahSakit = rs(0).value
'        rs.MoveNext
'        context.PasswordKey = rs(0).value
'    End If
'
'    strSQL = "SELECT Value FROM SettingGlobal where Prefix='UrlGenerateSEP'"
'    Call msubRecFO(rs, strSQL)
'    Dim url  As String
'    If rs.EOF = False Then
'        url = rs.Fields(0)
'        context.SetEndpointAskesLocal (url)
'        'Exit Sub
'    End If
'        'context
'    strSQL = "select NoSJP from pemakaianAsuransi where NoPendaftaran ='" & mstrNoPen & "'"
'    Call msubRecFO(rs, strSQL)
'    If (rs.EOF = False) Then
''        result = context.SimpanNoStrukKeServiceLocal(rs(0).value, mstrNoPen, context.KodeRumahSakit)
'        result = context.SimpanNoStrukKeServiceLocal21(rs(0).value, mstrNoPen)
'    End If
'   'result = context.SimpanNoStrukKeServiceLocal("No SEP", "No Transaksi", "Kode Rumah Sakit")
'
'End If
'Exit Sub
'SepEndPoint:
''     sp_JenisPasienJoinProgramBPJS
End Sub

Private Function sp_PasienRujukanNStrukOrder(f_kdRuanganTujuan As String) As Boolean
On Error GoTo hell
Dim F_tgldaftar As Date
sp_PasienRujukanNStrukOrder = True
dtpTglPendaftaran = DateAdd("s", 1, dtpTglPendaftaran.value)
Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdRuanganAsal", adChar, adParamInput, 3, dcRuangan.BoundText)
        .Parameters.Append .CreateParameter("KdRuanganTujuan", adChar, adParamInput, 3, f_kdRuanganTujuan)
        .Parameters.Append .CreateParameter("IdDokterPerujuk", adChar, adParamInput, 10, IIf(dcDokter.BoundText = "", strIDPegawaiAktif, dcDokter.BoundText))
        .Parameters.Append .CreateParameter("TglDirujuk", adDate, adParamInput, , Format(dtpTglPendaftaran, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("OutKode", adChar, adParamOutput, 10, Null)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, IIf(dcDokter.BoundText = "", strIDPegawaiAktif, dcDokter.BoundText))
        .Parameters.Append .CreateParameter("KdJenisOperasi", adChar, adParamInput, 2, Null)
        If TempKodeKelas = "" Then
            strSQL = "SELECT Value FROM SettingGlobal where Prefix='KdKelasDefaultRegistrasi'"
            Call msubRecFO(rs, strSQL)
            StrKelasPenunjang = rs("value")
            TempKodeKelas = rs("value")
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, StrKelasPenunjang)
        Else
            .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, TempKodeKelas)
        End If
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("StatusBayarDimuka", adChar, adParamInput, 1, "T")


        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_PasienRujukanDibayarDimuka"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada kesalahan dalam proses penyimpanan data", vbCritical, "Validasi"
            sp_PasienRujukanNStrukOrder = False
        Else
            If (Not IsNull(.Parameters("OutKode").value)) Then strOutputKode = .Parameters("OutKode").value
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
Exit Function
hell:
    Call msubPesanError
    sp_PasienRujukanNStrukOrder = False
End Function

Private Function sp_RegistrasiLab(f_kdRuanganPeriksa As String, f_strDokterPenanggungJawab As String, f_strRujukan As String, ByVal adoCommand As ADODB.Command) As Boolean
    On Error GoTo errLoad
    Dim strLokal As String
    sp_RegistrasiLab = True
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRujukanAsal", adChar, adParamInput, 2, f_strRujukan)
        .Parameters.Append .CreateParameter("NamaRujukanAsal", adVarChar, adParamInput, 50, Trim(dcRuangan.Text))
        .Parameters.Append .CreateParameter("NamaPerujuk", adVarChar, adParamInput, 50, dcDokter.Text)
        .Parameters.Append .CreateParameter("TglDirujuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, f_kdRuanganPeriksa)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, f_strDokterPenanggungJawab)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("NoLaboratorium", adChar, adParamOutput, 10, Null)
        .Parameters.Append .CreateParameter("TglRujukan", adDate, adParamInput, , Format(dtpTglPendaftaran, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, TempKodeKelas)
        .Parameters.Append .CreateParameter("OutputNoAntrian", adChar, adParamOutput, 3, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_RegistrasiLaboratoryPaket"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Pendaftaran Pasien ke Instalasi Laboratorium", vbCritical, "Validasi"
            sp_RegistrasiLab = False
       Else
            If (Not IsNull(.Parameters("NoLaboratorium").value)) Then mstrNoLab = .Parameters("NoLaboratorium").value
            Call Add_HistoryLoginActivity("Add_RegistrasiLaboratory")
        End If
'        txtNoLab.Text = mstrNoLab
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With

    Exit Function
errLoad:
    Call msubPesanError("sp_RegistrasiLab")
    sp_RegistrasiLab = False
End Function

'Store procedure untuk mengisi registrasi pasien
Private Function sp_RegistrasiRad(f_kdRuanganPeriksa As String, f_strDokterPenanggungJawab As String, f_strRujukan As String, ByVal adoCommand As ADODB.Command) As Boolean
  On Error GoTo errLoad
    sp_RegistrasiRad = True
    Set adoCommand = New ADODB.Command

    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRujukanAsal", adChar, adParamInput, 2, f_strRujukan)
        .Parameters.Append .CreateParameter("NamaRujukanAsal", adVarChar, adParamInput, 50, dcRuangan.Text)
        .Parameters.Append .CreateParameter("NamaPerujuk", adVarChar, adParamInput, 50, dcDokter.Text)
        .Parameters.Append .CreateParameter("TglDirujuk", adDate, adParamInput, , Format(dtpTglPendaftaran.value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, dcSubInstalasi.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, f_kdRuanganPeriksa)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, f_strDokterPenanggungJawab)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("NoRadiology", adChar, adParamOutput, 10, Null)
            .Parameters.Append .CreateParameter("TglRujukan", adDate, adParamInput, , Format(dtpTglPendaftaran, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, TempKodeKelas)
        .Parameters.Append .CreateParameter("OutputNoAntrian", adChar, adParamOutput, 3, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_RegistrasiRadiologyPaKet"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").value = 0) Then
            MsgBox "Ada Kesalahan dalam Pendaftaran Pasien ke Instalasi Radiologi", vbCritical, "Validasi"
            sp_RegistrasiRad = False
        Else
            If Not IsNull(.Parameters("NoRadiology").value) Then mstrNoRad = .Parameters("NoRadiology").value
'            txtNoRad.Text = mstrNoRad
            Call Add_HistoryLoginActivity("Add_RegistrasiRadiology")
        End If

        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    sp_RegistrasiRad = False
End Function

Private Function sp_perbaikandatakunjunganpasien(f_txtnocm As String, f_tgl As String, f_ruangan As String)
On Error GoTo errLoad
    sp_perbaikandatakunjunganpasien = True
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn
    
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("nocm", adChar, adParamInput, 8, f_txtnocm)
        .Parameters.Append .CreateParameter("tgl1", adDate, adParamInput, , f_tgl)
        .Parameters.Append .CreateParameter("ruangan", adVarChar, adParamInput, 200, f_ruangan)
    
        .ActiveConnection = dbConn
        .CommandText = "UpdatePerbaikanDataKunjunganPasien"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("RETURN_VALUE").value <> 0 Then
            MsgBox "a", vbCritical, "Validasi"
            sp_perbaikandatakunjunganpasien = False
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
Exit Function
errLoad:
    Call msubPesanError
End Function

Public Sub CekJenisJasaPelayananRuangan(f_namaruangan As String)
    'untuk mengubah jenis pelayanan publik / executive, jadi otomatis mengikuti dari mappingan
    strSQL = "select DetailJenisJasaPelayanan.KdDetailJenisJasaPelayanan, DetailJenisJasaPelayanan.DetailJenisJasaPelayanan from Ruangan inner join DetailJenisJasaPelayanan on Ruangan.KdDetailJenisJasaPelayanan = DetailJenisJasaPelayanan.KdDetailJenisJasaPelayanan where NamaRuangan = '" & f_namaruangan & "'"
    Call msubRecFO(rs, strSQL)
    dcKelasPelayanan.BoundText = rs(0)
    dcKelasPelayanan.Text = rs(1)
End Sub

Public Sub PostingHutangPenjaminPasien_AU(fNoRegistrasi As String, strStatus As String)
    On Error GoTo hell_
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, fNoRegistrasi)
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

Private Sub SubLoadAsuransi()
On Error GoTo errLoad
strSQL2 = "SELECT * FROM SettingGlobal where Prefix='FrmUbahJenisPasienOtomatis'"
Call msubRecFO(rs2, strSQL2)

If rs2("Value") = "Y" Then

    strSQL = "Select * from V_DaftarAsuransi where  NoCM = '" & txtNoCM.Text & "' and IdPenjamin in(SELECT IdPenjamin FROM dbo.PenjaminKelompokPasien where KdKelompokPasien='" & dcKelompokPasien.BoundText & "') "
    Call msubRecFO(rs, strSQL)
    
    If rs.EOF = False Then
        With frmUbahJenisPasien
            .Show
            If (tempKelompokPasien = dcKelompokPasien.BoundText) Then
                .dcPenjamin.Text = rs.Fields("NamaPenjamin")
                .dcPerusahaan.Text = rs.Fields("InstitusiAsal")
                .dcGolonganAsuransi.Text = rs.Fields("NamaGolongan")
                .txtNoKartuPA.Text = rs.Fields("IdAsuransi")
                .txtNipPA.Text = rs.Fields("IdPeserta")
            End If
            .txtNamaPA.Text = rs.Fields("NamaPeserta")
            .dtpTglLahirPA.value = rs.Fields("TglLahir")
            .txtAlamatPA.Text = rs.Fields("Alamat")
        End With
    End If
    
    '    'Menampilkan data asuransi pasien yang terakhir 06062017 dadan
    '    strSQL = "SELECT top 1 * FROM v_PemakaianAsuransi WHERE NoCM = '" & txtNoCM.Text & "' and StatusEnabled='1' and IdPenjamin in(SELECT IdPenjamin FROM dbo.PenjaminKelompokPasien where KdKelompokPasien='" & dcKelompokPasien.BoundText & "')  order by NoPendaftaran desc"
    '    Set rs = Nothing
    '    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    '    If rs.EOF = False Then
    '        With frmUbahJenisPasien
    '            .Show
    '            .dcPenjamin.Text = rs.Fields("NamaPenjamin")
    '            .dcPenjamin.BoundText = rs.Fields("IdPenjamin")
    '
    '            .dcGolonganAsuransi.BoundText = IIf(IsNull(rs.Fields("KdGolongan")), "", rs.Fields("KdGolongan"))
    '            .txtNamaPA.Text = rs.Fields("NamaPeserta")
    '            .dtpTglLahirPA.value = rs.Fields("TglLahir")
    '            .txtAlamatPA.Text = rs.Fields("Alamat")
    '            .txtNoKartuPA.Text = rs.Fields("IdAsuransi")
    '            .txtNipPA.Text = IIf(IsNull(rs.Fields("IdPeserta")), "-", rs.Fields("IdPeserta"))
    '            .dcKelasDitanggung.BoundText = rs.Fields("KdKelasDitanggung")
    '            .dcHubungan.BoundText = rs.Fields("KdHubungan")
    '        End With
    '    End If
    
    
    ''-========================================================================= dihidupkan oleh ipal tgl 13 juli 2017 kalau bridging hapus semua yg di tandai
    strSQL1 = "Select * from V_AsuransiPasien where NoCM = '" & txtNoCM.Text & "' and IdPenjamin in(SELECT IdPenjamin FROM dbo.PenjaminKelompokPasien where KdKelompokPasien='" & dcKelompokPasien.BoundText & "') order by TglSJP desc "
    Call msubRecFO(rs1, strSQL1)
    
    If rs1.EOF = False Then
        With frmUbahJenisPasien
    
                .chkDiriSendiri.value = vbChecked
                .chkCheckkartu.value = vbUnchecked
                .chkNoSJP.value = vbChecked
                .chkKelengkapan.value = vbChecked

                .txtNoKartuPA.Text = rs1("idAsuransi").value
                .dcPenjamin.Text = rs1("NamaPenjamin").value
                .dcPerusahaan.Text = rs1("InstitusiAsal").value
                .dcGolonganAsuransi.BoundText = IIf(IsNull(rs1("KdGolongan").value), "02", rs1("KdGolongan").value)
                .txtAnakKe.Text = IIf(IsNull(rs1("AnakKe").value), "0", rs1("AnakKe").value)
'                .txtnosjp.Text = IIf(IsNull(rs1("NoSJP").value), "-", rs1("NoSJP").value)
                .txtNoBP.Text = IIf(IsNull(rs1("NoBP").value), "-", rs1("NoBP").value)
                .dcUnitKerja.BoundText = IIf(IsNull(rs1("UnitBagian").value), "-", rs1("UnitBagian").value)
                strSQL = "SELECT DISTINCT KdKelas, DeskKelas FROM V_KelasDitanggungPenjamin WHERE (IdPenjamin = '" & frmUbahJenisPasien.dcPenjamin.BoundText & "') AND KdKelompokPasien = '" & frmUbahJenisPasien.dcJenisPasien.BoundText & "'"
                Call msubDcSource(frmUbahJenisPasien.dcKelasDitanggung, rs, strSQL)
                .dcKelasDitanggung.BoundText = IIf(IsNull(rs1("KdKelasDiTanggung").value), "01", rs1("KdKelasDiTanggung").value)
                strSQL = "SELECT KdRujukanAsal, RujukanAsal FROM RujukanAsal where StatusEnabled='1' and (RujukanAsal LIKE '%" & frmUbahJenisPasien.dcAsalRujukan.Text & "%')"
                Call msubRecFO(rs, strSQL)
                .dcAsalRujukan.BoundText = IIf(IsNull(rs1("KdRujukanAsal").value), "02", rs1("KdRujukanAsal").value)
'                .txtNoRujukan.Text = IIf(IsNull(rs1("NoRujukan").value), "-", rs1("NoRujukan").value)
                .dcNamaAsalRujukan.BoundText = IIf(IsNull(rs1("SubRujukanAsal").value), "Puskesmas", rs1("SubRujukanAsal").value)
                .dcNamaPerujuk.Text = IIf(IsNull(rs1("NamaPerujuk").value), "-", rs1("NamaPerujuk").value)
                .DcDiagnosa.Text = IIf(IsNull(rs1("DiagnosaRujukan").value), "-", rs1("DiagnosaRujukan").value)
    
                
                If .dcJenisPasien.BoundText = "02" Then
                    .chkCheckkartu.value = 1
                End If
                
            If Not IsNull(rs1.Fields("Alamat").value) Then .txtAlamatPA.Text = rs1.Fields("Alamat").value
    
    
'            Call frmUbahJenisPasien.cmdSimpan_Click
'            frmUbahJenisPasien.cmdTutup_Click
    
    '       MsgBox "Pasien '" & txtNamaPasien.Text & "' Adalah Pasien '" & dcKelompokPasien.Text & "'", vbInformation
'            Call CmdSimpan_Click
    
        End With
    Else
        With frmUbahJenisPasien
         .chkDiriSendiri.value = vbChecked
         .chkCheckkartu.value = vbUnchecked
         .chkNoSJP.value = vbChecked
         .chkKelengkapan.value = vbChecked
        End With
    End If
    ''-========================================================================== kalau bridging hapus semua yg di tandai
Else
    With frmUbahJenisPasien
         .chkDiriSendiri.value = vbChecked
         .chkCheckkartu.value = vbUnchecked
         .chkNoSJP.value = vbChecked
         .chkKelengkapan.value = vbChecked
    End With
End If

If frmUbahJenisPasien.dcJenisPasien.BoundText = "02" Then
    frmUbahJenisPasien.chkCheckkartu.value = 1
End If

Exit Sub
errLoad:
    Call msubPesanError
End Sub
