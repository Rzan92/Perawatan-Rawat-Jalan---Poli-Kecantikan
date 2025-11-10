VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmlaporanjadwaloperasi 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst 2000 - Jadwal Operasi"
   ClientHeight    =   8670
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14115
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Frmjadwaloperasi.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   14115
   Begin VB.Frame Frame2 
      Caption         =   "Cari Data Pasien"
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
      TabIndex        =   7
      Top             =   7680
      Width           =   14085
      Begin VB.CommandButton Command1 
         Caption         =   "Penindak"
         Height          =   495
         Left            =   10680
         TabIndex        =   18
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtParameter 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   450
         Width           =   2655
      End
      Begin VB.CommandButton cmdCetak 
         Caption         =   "&Cetak"
         Height          =   495
         Left            =   8880
         TabIndex        =   5
         Top             =   240
         Width           =   1665
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   12240
         TabIndex        =   6
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Masukkan  Nama Pasien / No.CM"
         Height          =   210
         Left            =   120
         TabIndex        =   11
         Top             =   195
         Width           =   2640
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Jadwal Operasi"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6675
      Left            =   0
      TabIndex        =   8
      Top             =   960
      Width           =   14115
      Begin VB.Frame Frame4 
         Caption         =   "Penindak"
         Height          =   3135
         Left            =   4800
         TabIndex        =   16
         Top             =   1320
         Visible         =   0   'False
         Width           =   5655
         Begin VB.CommandButton Command2 
            Caption         =   "Tutup"
            Height          =   375
            Left            =   3960
            TabIndex        =   19
            Top             =   2520
            Width           =   1335
         End
         Begin MSDataGridLib.DataGrid dgdata2 
            Height          =   2055
            Left            =   240
            TabIndex        =   17
            Top             =   360
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   3625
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
               MarqueeStyle    =   3
               AllowRowSizing  =   0   'False
               BeginProperty Column00 
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
      End
      Begin VB.OptionButton optrencana 
         Caption         =   "Rencana Operasi"
         Height          =   255
         Left            =   3720
         TabIndex        =   13
         Top             =   600
         Width           =   1815
      End
      Begin VB.OptionButton optselesai 
         Caption         =   "Selesai Operasi"
         Height          =   255
         Left            =   5880
         TabIndex        =   12
         Top             =   600
         Width           =   1575
      End
      Begin VB.Frame Frame3 
         Caption         =   "Periode Tanggal Selesai Operasi"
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
         Left            =   8160
         TabIndex        =   9
         Top             =   150
         Width           =   5775
         Begin VB.CommandButton cmdCari 
            Caption         =   "Cari"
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
         Begin MSComCtl2.DTPicker DTPickerAwal 
            Height          =   375
            Left            =   840
            TabIndex        =   0
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy HH:mm"
<<<<<<< .mine
            Format          =   84738051
||||||| .r468
            Format          =   129826819
=======
            Format          =   138018819
>>>>>>> .r524
            UpDown          =   -1  'True
            CurrentDate     =   38212
         End
         Begin MSComCtl2.DTPicker DTPickerAkhir 
            Height          =   375
            Left            =   3480
            TabIndex        =   1
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy HH:mm"
<<<<<<< .mine
            Format          =   10747907
||||||| .r468
            Format          =   129826819
=======
            Format          =   138018819
>>>>>>> .r524
            UpDown          =   -1  'True
            CurrentDate     =   38212
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "s/d"
            Height          =   210
            Left            =   3120
            TabIndex        =   10
            Top             =   315
            Width           =   255
         End
      End
      Begin MSDataGridLib.DataGrid dgData 
         Height          =   5295
         Left            =   120
         TabIndex        =   3
         Top             =   1080
         Width           =   13815
         _ExtentX        =   24368
         _ExtentY        =   9340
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
            MarqueeStyle    =   3
            AllowRowSizing  =   0   'False
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcRuanganPerujuk 
         Height          =   360
         Left            =   240
         TabIndex        =   14
         Top             =   525
         Visible         =   0   'False
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Ruangan Perujuk"
         Height          =   210
         Left            =   240
         TabIndex        =   15
         Top             =   240
         Visible         =   0   'False
         Width           =   1380
      End
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   12240
      Picture         =   "Frmjadwaloperasi.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "Frmjadwaloperasi.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "Frmjadwaloperasi.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12375
   End
End
Attribute VB_Name = "frmlaporanjadwaloperasi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strFilter As String
Dim strFilter1 As String


Private Sub Command1_Click()
Frame4.Visible = True
strSQL = "SELECT JenisPetugasPelaksana_M.JenisPetugasPe, DataPegawai.NamaLengkap, JadwalOperasiPelaksana_M.Noriwayat" & _
             " FROM JadwalOperasiPelaksana_M INNER JOIN JenisPetugasPelaksana_M ON JadwalOperasiPelaksana_M.Kdjenispetugaspelaksana = JenisPetugasPelaksana_M.KdJenisPetugasPe INNER JOIN " & _
             " DataPegawai ON JadwalOperasiPelaksana_M.Idpegawai = DataPegawai.IdPegawai where noriwayat = '" & dgData.Columns("no riwayat") & "'"
 Set rs1 = Nothing
    rs1.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    
    Set dgdata2.DataSource = rs1
    
    Exit Sub
End Sub

Private Sub Command2_Click()
Frame4.Visible = False
End Sub

Private Sub dcRuanganPerujuk_GotFocus()
        Call msubDcSource(dcRuanganPerujuk, rs, "SELECT kdRuangan, NamaRuangan FROM V_RuanganPerujukRujukanBukuRegistrasi where kdruangan not in ('" & mstrKdRuangan & "') and StatusEnabled='1' order by NamaRuangan")
End Sub



Private Sub cmdCari_Click()
    On Error GoTo hell
    
'    strFilter1 = " and KelasPelayanan like '%" & dcKelas.Text & "%' and NamaSubInstalasi like '%" & dcKasusPenyakit.Text & "%' and JenisKelamin like '%" & cbJK.Text & "%' and Kecamatan Like '%" & dcAsalPasien.Text & "%' and JenisPasien like '%" & dcJenisPasien.Text & "%' and KdRuangan='" & mstrKdRuangan & "'  "
'
'    strFilter = " (NoCM like '%" & txtParameter.Text & "%' OR NamaLengkap like '%" & txtParameter.Text & "%') AND TglPendaftaran BETWEEN '" & _
'    Format(DTPickerAwal.Value, "yyyy/MM/dd HH:mm:00") & "' AND '" & _
'    Format(DTPickerAkhir.Value, "yyyy/MM/dd HH:mm:59") & "' " & strStatus & strStatuspasienRS & strStatuspasienRuangan & strStatusJenisKelamin & strStatusKondisiPulang & strstatusRuanganPerujuk & strFilter1

    Call subLoadData(strFilter)
    'lblJumData.Caption = "Data 0/" & rs.RecordCount
    Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub cmdCetak_Click()
    On Error GoTo errLoad
    mdTglAwal = DTPickerAwal.Value
    mdTglAkhir = DTPickerAkhir.Value
'   Call subLoadData(strFilter)
    If dgData.ApproxCount <> 0 Then
        vLaporan = ""
        If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
            If optrencana.Value = True Then
            strSQL = "SELECT NoCM ,NamaPasien ,JK ,NamaRuangan ,TglRencanaOperasi ,TglMulaiAnastesi ,TglSelesaiAnastesi ,TglMulaiOperasi ,TglSelesaiOperasi ,JenisOperasi ,JenisPetugasPelaksana_M.JenisPetugasPe ,DataPegawai.NamaLengkap ,JadwalOperasiPelaksana_M.Noriwayat " & _
                     "FROM V_JadwalOperasiNew " & _
                     "LEFT OUTER JOIN JadwalOperasiPelaksana_M ON V_JadwalOperasiNew.NoRiwayat = JadwalOperasiPelaksana_M.Noriwayat " & _
                     "LEFT OUTER JOIN JenisPetugasPelaksana_M ON JadwalOperasiPelaksana_M.Kdjenispetugaspelaksana = JenisPetugasPelaksana_M.KdJenisPetugasPe " & _
                     "LEFT OUTER JOIN DataPegawai ON JadwalOperasiPelaksana_M.Idpegawai = DataPegawai.IdPegawai " & _
                     "WHERE tglselesaioperasi IS NULL ORDER BY TglRencanaOperasi"
            Else
            strSQL = "SELECT DISTINCT NoCM ,NamaPasien ,JK ,NamaRuangan ,TglRencanaOperasi ,TglMulaiAnastesi ,TglSelesaiAnastesi ,TglMulaiOperasi ,TglSelesaiOperasi ,JenisOperasi ,JenisPetugasPelaksana_M.JenisPetugasPe ,DataPegawai.NamaLengkap ,JadwalOperasiPelaksana_M.Noriwayat " & _
                     "FROM V_JadwalOperasiNew " & _
                     "LEFT OUTER JOIN JadwalOperasiPelaksana_M ON V_JadwalOperasiNew.NoRiwayat = JadwalOperasiPelaksana_M.Noriwayat " & _
                     "LEFT OUTER JOIN JenisPetugasPelaksana_M ON JadwalOperasiPelaksana_M.Kdjenispetugaspelaksana = JenisPetugasPelaksana_M.KdJenisPetugasPe " & _
                     "LEFT OUTER JOIN DataPegawai ON JadwalOperasiPelaksana_M.Idpegawai = DataPegawai.IdPegawai " & _
                     "WHERE tglselesaioperasi IS NOT NULL AND V_JadwalOperasiNew.tglselesaioperasi BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd HH:mm:ss") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd HH:mm:ss") & "' " & _
                     "Order By tglselesaioperasi"
            End If
'            strSQL = "SELECT * FROM BukuRegisterALL_V WHERE " _
'            & strFilter


        FrmCetakJadwalOperasi.Show
        cmdCetak.Enabled = True
    Else
        MsgBox "Tidak ada data", vbInformation, "information"
        Exit Sub
    End If
    

        
    Exit Sub
errLoad:
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dcJenisPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then
        If dcJenisPasien.MatchedWithList = True Then dcJenisPasien.SetFocus
        strSQL = "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' and (JenisPasien LIKE '%" & dcJenisPasien.Text & "%')"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then
            dcJenisPasien.Text = ""
            Exit Sub
        End If
        dcJenisPasien.BoundText = rs(0).Value
        dcJenisPasien.Text = rs(1).Value
    End If
End Sub

Private Sub dgData_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgData
    WheelHook.WheelHook dgData
End Sub

Private Sub dgData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error Resume Next
    lblJumData.Caption = "Data " & dgData.Bookmark & "/" & dgData.ApproxCount
End Sub

Private Sub DTPickerAkhir_Change()
    'DTPickerAkhir.MaxDate = Now
End Sub

Private Sub DTPickerAkhir_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdCari.SetFocus
End Sub

Private Sub DTPickerAwal_Change()
    DTPickerAwal.MaxDate = Now
End Sub

Private Sub DTPickerAwal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then DTPickerAkhir.SetFocus
End Sub

Private Sub DTPickerAwal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then DTPickerAkhir.SetFocus
End Sub

Private Sub Form_Load()
    On Error GoTo hell
    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    Frame3.Visible = False
    With Me
        .DTPickerAwal.Value = Format(Now, "dd MMM yyyy 00:00:00")
        .DTPickerAkhir.Value = Format(Now, "dd MMM yyyy 23:59:59")
    End With
'    Call subSetGrid
'    Call msubDcSource(dcJenisPasien, rs, "SELECT KdKelompokPasien, JenisPasien FROM KelompokPasien where StatusEnabled='1' order by JenisPasien")
    Call msubDcSource(dcRuanganPerujuk, rs, "SELECT kdruangan, namaruangan FROM ruangan where StatusEnabled='1' order by namaruangan")
    optrencana.Value = True
    Call cmdCari_Click

    Exit Sub
hell:
    Call msubPesanError
    Resume 0
End Sub

Private Sub subLoadData(f_strFilter As String)
    On Error GoTo errLoad
   
    If optrencana.Value = True Then
    strSQL = "select distinct nocm,namapasien,jk,namaruangan,nopendaftaran,noibs,tglrencanaoperasi,tglmulaianastesi,tglselesaianastesi,tglmulaioperasi,tglselesaioperasi,jenisoperasi,noriwayat from V_JadwalOperasiNew where tglselesaioperasi is null and (namapasien like '%" & txtParameter.Text & "%' or nocm like '%" & txtParameter.Text & "%')"
    Else
        If DTPickerAwal.Value > DTPickerAkhir.Value Then
        MsgBox "Masukan tanggal dengan benar!", vbExclamation
        DTPickerAwal.Value = Format(Now, "dd MMM yyyy 00:00:00")
        DTPickerAkhir.Value = Format(Now, "dd MMM yyyy 23:59:59")
        Else
        strSQL = "select distinct nocm,namapasien,jk,namaruangan,nopendaftaran,noibs,tglrencanaoperasi,tglmulaianastesi,tglselesaianastesi,tglmulaioperasi,tglselesaioperasi,jenisoperasi,noriwayat from V_JadwalOperasiNew where tglselesaioperasi is not null and tglselesaioperasi between '" & Format(DTPickerAwal.Value, "yyyy/MM/dd HH:mm:ss") & "' and '" & Format(DTPickerAkhir.Value, "yyyy/MM/dd HH:mm:ss") & "' and (namapasien like '%" & txtParameter.Text & "%' or nocm like '%" & txtParameter.Text & "%')"
        End If
    End If
    
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    
    Set dgData.DataSource = rs
    Call subSetGrid
    
    Exit Sub
errLoad:
    msubPesanError
'    Resume 0
End Sub

Private Sub subSetGrid()

    With dgData
        
        .Columns(0).Caption = "NO.RM"
        .Columns(0).Width = 1500
        .Columns(1).Caption = "Nama Pasien"
        .Columns(1).Width = 2200
        .Columns(2).Caption = "JK"
        .Columns(2).Width = 300
        .Columns(3).Caption = "Ruangan Perujuk"
        .Columns(3).Width = 1500
        .Columns(4).Caption = "Nopendaftaran"
        .Columns(4).Width = 1500
        
        .Columns(5).Caption = "No.IBS"
        .Columns(5).Width = 1500
        
        .Columns(6).Caption = "TGL.Rencana Operasi"
        .Columns(6).Width = 1500
        .Columns(7).Caption = "TGL.Mulai Anastesi"
        .Columns(7).Width = 1800
        .Columns(8).Caption = "TGL.Selesai Anastesi"
        .Columns(8).Width = 1500
        .Columns(9).Caption = "TGL.Mulai Operasi"
        .Columns(9).Width = 1500
        .Columns(10).Caption = "TGL.Selesai Operasi"
        .Columns(10).Width = 1500
        .Columns(11).Caption = "Jenis Operasi"
        .Columns(11).Width = 1500
        .Columns(12).Caption = "No riwayat"
        .Columns(12).Width = 1500

    End With
End Sub

Private Sub optrencana_Click()
cmdCari_Click
Frame3.Visible = False
End Sub

Private Sub optselesai_Click()
cmdCari_Click
Frame3.Visible = True
End Sub

Private Sub txtParameter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then Call cmdCari_Click
End Sub

