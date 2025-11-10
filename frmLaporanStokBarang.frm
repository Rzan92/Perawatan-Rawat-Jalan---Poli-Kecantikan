VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmLaporanStokBarang 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " Laporan Stok Barang"
   ClientHeight    =   4155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9270
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLaporanStokBarang.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   9270
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame5 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   5
      Top             =   3240
      Width           =   9255
      Begin VB.CommandButton cmdSpreadSheet 
         Caption         =   "&Cetak"
         Height          =   495
         Left            =   4920
         TabIndex        =   0
         Top             =   240
         Width           =   2055
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "&Tutup"
         Height          =   495
         Left            =   7080
         TabIndex        =   1
         Top             =   240
         Width           =   2055
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Filter By"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   0
      TabIndex        =   2
      Top             =   1080
      Width           =   9255
      Begin VB.CheckBox chkTampil 
         Caption         =   "Tampilkan Berdasarkan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   960
         Width           =   2415
      End
      Begin VB.Frame fraFilter 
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
         Height          =   1095
         Left            =   120
         TabIndex        =   4
         Top             =   960
         Width           =   9015
         Begin MSDataListLib.DataCombo dcJenis 
            Height          =   330
            Left            =   120
            TabIndex        =   7
            Top             =   600
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcDetailJenis 
            Height          =   330
            Left            =   2040
            TabIndex        =   9
            Top             =   600
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcAsal 
            Height          =   330
            Left            =   4080
            TabIndex        =   11
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcGolongan 
            Height          =   330
            Left            =   5640
            TabIndex        =   14
            Top             =   600
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcStatus 
            Height          =   330
            Left            =   7440
            TabIndex        =   16
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin VB.Label Label7 
            Caption         =   "Status Barang"
            Height          =   255
            Left            =   7440
            TabIndex        =   17
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label Label6 
            Caption         =   "Golongan Barang"
            Height          =   255
            Left            =   5640
            TabIndex        =   15
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label Label5 
            Caption         =   "Asal Barang"
            Height          =   255
            Left            =   4080
            TabIndex        =   12
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label Label4 
            Caption         =   "Detail Jenis Barang"
            Height          =   255
            Left            =   2040
            TabIndex        =   10
            Top             =   360
            Width           =   1815
         End
         Begin VB.Label Label3 
            Caption         =   "Jenis Barang"
            Height          =   255
            Left            =   120
            TabIndex        =   8
            Top             =   360
            Width           =   2535
         End
      End
      Begin MSDataListLib.DataCombo dcKelompokBarang 
         Height          =   330
         Left            =   120
         TabIndex        =   18
         Top             =   480
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.Label Label2 
         Caption         =   "Kelompok Barang"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   2895
      End
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   1800
      _cx             =   3175
      _cy             =   1720
      FlashVars       =   ""
      Movie           =   ""
      Src             =   ""
      WMode           =   "Window"
      Play            =   -1  'True
      Loop            =   -1  'True
      Quality         =   "High"
      SAlign          =   ""
      Menu            =   0   'False
      Base            =   ""
      AllowScriptAccess=   ""
      Scale           =   "ShowAll"
      DeviceFont      =   0   'False
      EmbedMovie      =   0   'False
      BGColor         =   ""
      SWRemote        =   ""
      MovieData       =   ""
      SeamlessTabbing =   -1  'True
      Profile         =   0   'False
      ProfileAddress  =   ""
      ProfilePort     =   0
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   7440
      Picture         =   "FrmLaporanStokBarang.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "FrmLaporanStokBarang.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Height          =   210
      Left            =   4200
      TabIndex        =   3
      Top             =   2880
      Width           =   60
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "FrmLaporanStokBarang.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9495
   End
End
Attribute VB_Name = "frmLaporanStokBarang"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkTampil_Click()
On Error GoTo errLoad
    If chkTampil.Value = 1 Then
        fraFilter.Enabled = True
        dcJenis.SetFocus
    Else
        fraFilter.Enabled = False
        DcAsal.Text = ""
        dcGolongan.Text = ""
        dcStatus.Text = ""
        dcDetailJenis.Text = ""
        dcJenis.Text = ""
    End If
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub cmdSpreadSheet_Click()
On Error GoTo errLoad
    vLaporan = ""
    If dcKelompokBarang.Text = "" Then
        MsgBox "Kelompok Barang Harus Diisi", vbInformation
    Else
        If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
        
        If dcKelompokBarang.BoundText = "02" Then
            If bolStatusFIFO = True Then
                strSQL = "SELECT * " & _
                         " FROM V_LaporanAmbilStockBarangFIFO " & _
                         " WHERE KdRuangan = '" & mstrKdRuangan & "' and [Jenis Barang] like '%" & dcJenis.Text & "%' and DetailJenisBarang like '%" & dcDetailJenis.Text & "%' " & _
                         " and [Asal Barang] like '%" & DcAsal.Text & "%' and (GolonganBarang like '%" & dcGolongan.Text & "%' OR Golonganbarang is null) " & _
                         " and (StatusBarang like '%" & dcStatus.Text & "%' or statusbarang is null) order by [Nama Barang] "
            Else
            
                strSQL = "SELECT * " & _
                         " FROM V_LaporanAmbilStockBarang " & _
                         " WHERE KdRuangan = '" & mstrKdRuangan & "' and [Jenis Barang] like '%" & dcJenis.Text & "%' and DetailJenisBarang like '%" & dcDetailJenis.Text & "%' " & _
                         " and [Asal Barang] like '%" & DcAsal.Text & "%' and (GolonganBarang like '%" & dcGolongan.Text & "%' OR Golonganbarang is null) " & _
                         " and (StatusBarang like '%" & dcStatus.Text & "%' or statusbarang is null) order by [Nama Barang] "
            End If
            
        Else
            strSQL = " SELECT * " & _
                     " FROM V_LaporanInfoStokNonMedisRuanganFIFO " & _
                     " WHERE KdRuangan = '" & mstrKdRuangan & "' and [Jenis Barang] like '%" & dcJenis.Text & "%' and DetailJenisBarang like '%" & dcDetailJenis.Text & "%' " & _
                     " and [Asal Barang] like '%" & DcAsal.Text & "%' and (GolonganBarang like '%" & dcGolongan.Text & "%' OR Golonganbarang is null) " & _
                     " and (StatusBarang like '%" & dcStatus.Text & "%' or statusbarang is null) order by [Nama Barang] "
        End If
        
            Call msubRecFO(rs, strSQL)
            frm_cetak_LaporanStokBarang.Show
            
    End If

Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dcDetailJenis_Click(Area As Integer)
    Call msubDcSource(dcDetailJenis, rs, "SELECT KdDetailJenisBarang, DetailJenisBarang FROM DetailJenisBarang where KdJenisBarang='" & dcJenis.BoundText & "' ORDER BY DetailJenisBarang")
End Sub

Private Sub dcJenis_GotFocus()
    Call msubDcSource(dcJenis, rs, "SELECT KdJenisBarang, JenisBarang FROM JenisBarang where KdKelompokBarang='" & dcKelompokBarang.BoundText & "' ORDER BY JenisBarang")
End Sub

Private Sub dcKelompokBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then chkTampil.SetFocus
    dcKelompokBarang.Text = Trim(StrConv(dcKelompokBarang.Text, vbUpperCase))
End Sub

Private Sub Form_Load()
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)

    Call msubDcSource(dcKelompokBarang, rs, "SELECT KdKelompokBarang, KelompokBarang FROM KelompokBarang where KdKelompokBarang in ('01','02') ORDER BY KelompokBarang")
    Call msubDcSource(dcJenis, rs, "SELECT KdJenisBarang, JenisBarang FROM JenisBarang ORDER BY JenisBarang")
    Call msubDcSource(dcDetailJenis, rs, "SELECT KdDetailJenisBarang, DetailJenisBarang FROM DetailJenisBarang ORDER BY DetailJenisBarang")
    Call msubDcSource(DcAsal, rs, "SELECT KdAsal, NamaAsal FROM AsalBarang ORDER BY NamaAsal")
    Call msubDcSource(dcGolongan, rs, "SELECT KdGolBarang, GolonganBarang FROM GolonganBarang ORDER BY GolonganBarang")
    Call msubDcSource(dcStatus, rs, "SELECT KdStatusBarang, StatusBarang FROM StatusBarang ORDER BY StatusBarang")
    
End Sub
