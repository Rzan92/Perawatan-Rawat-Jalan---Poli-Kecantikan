VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmInfoPengajuanCutiRuangan 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Informasi  PengajuanCuti Ruangan"
   ClientHeight    =   8790
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13830
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmInfoPengajuanCutiRuangan.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8790
   ScaleWidth      =   13830
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   0
      TabIndex        =   7
      Top             =   7920
      Width           =   13815
      Begin VB.TextBox txtcari 
         Height          =   375
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   3015
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   520
         Left            =   12240
         TabIndex        =   6
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdCetak 
         Caption         =   "Ceta&k"
         Height          =   520
         Left            =   10560
         TabIndex        =   5
         Top             =   240
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Cari Nama Atau No CM"
         Height          =   255
         Left            =   3360
         TabIndex        =   18
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Informasi Pengajuan Cuti"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6975
      Left            =   0
      TabIndex        =   8
      Top             =   960
      Width           =   13815
      Begin VB.Frame frverif 
         Caption         =   "Verifikasi"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3975
         Left            =   600
         TabIndex        =   19
         Top             =   1680
         Visible         =   0   'False
         Width           =   12495
         Begin VB.CommandButton Command3 
            Caption         =   "Batal"
            Height          =   495
            Left            =   9960
            TabIndex        =   40
            Top             =   3120
            Width           =   1815
         End
         Begin VB.CommandButton Command2 
            Caption         =   "Tolak"
            Height          =   495
            Left            =   7920
            TabIndex        =   39
            Top             =   3120
            Width           =   1815
         End
         Begin VB.CommandButton Command1 
            Caption         =   "Verif"
            Height          =   495
            Left            =   6000
            TabIndex        =   38
            Top             =   3120
            Width           =   1695
         End
         Begin VB.TextBox txtketeranganverif1 
            Height          =   975
            Left            =   7320
            MultiLine       =   -1  'True
            TabIndex        =   37
            Top             =   1560
            Width           =   4695
         End
         Begin VB.TextBox txtcutiyangdiverif1 
            Height          =   315
            Left            =   2280
            TabIndex        =   35
            Top             =   3240
            Width           =   975
         End
         Begin VB.TextBox txtketerangan1 
            Enabled         =   0   'False
            Height          =   975
            Left            =   7320
            MultiLine       =   -1  'True
            TabIndex        =   33
            Top             =   360
            Width           =   4695
         End
         Begin VB.TextBox txtcutiyangdiambil1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            TabIndex        =   32
            Top             =   2760
            Width           =   975
         End
         Begin VB.TextBox txtpegawai1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            TabIndex        =   31
            Top             =   840
            Width           =   3255
         End
         Begin VB.TextBox txttanggalpengajuan1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            TabIndex        =   30
            Top             =   1320
            Width           =   2775
         End
         Begin VB.TextBox txtruangankerja1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            TabIndex        =   29
            Top             =   1800
            Width           =   3135
         End
         Begin VB.TextBox txttanggalcuti1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            TabIndex        =   28
            Top             =   2280
            Width           =   2775
         End
         Begin VB.TextBox txtkdpengajuan1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            TabIndex        =   26
            Top             =   360
            Width           =   2295
         End
         Begin VB.Label Label13 
            Caption         =   " Hari"
            Height          =   255
            Left            =   3360
            TabIndex        =   42
            Top             =   3240
            Width           =   975
         End
         Begin VB.Label Label12 
            Caption         =   " Hari"
            Height          =   255
            Left            =   3360
            TabIndex        =   41
            Top             =   2760
            Width           =   975
         End
         Begin VB.Label Label11 
            Caption         =   "Ket. Verif"
            Height          =   255
            Left            =   6120
            TabIndex        =   36
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label Label10 
            Caption         =   "Cuti yang di Verif"
            Height          =   255
            Left            =   360
            TabIndex        =   34
            Top             =   3240
            Width           =   1575
         End
         Begin VB.Label Label9 
            Caption         =   "Keterangan"
            Height          =   255
            Left            =   6120
            TabIndex        =   27
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label8 
            Caption         =   "Kd Pengajuan"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label7 
            Caption         =   "Cuti Yang di Ambil"
            Height          =   255
            Left            =   360
            TabIndex        =   24
            Top             =   2760
            Width           =   1575
         End
         Begin VB.Label Label6 
            Caption         =   "Tanggal Cuti"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   2280
            Width           =   1575
         End
         Begin VB.Label Label5 
            Caption         =   "Ruang Kerja"
            Height          =   375
            Left            =   360
            TabIndex        =   22
            Top             =   1800
            Width           =   975
         End
         Begin VB.Label Label4 
            Caption         =   "Tangal Pengajuan"
            Height          =   375
            Left            =   360
            TabIndex        =   21
            Top             =   1320
            Width           =   1695
         End
         Begin VB.Label Label2 
            Caption         =   "Pegawai"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   840
            Width           =   975
         End
      End
      Begin VB.Frame frruangan 
         Caption         =   "Ruangan"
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
         Left            =   360
         TabIndex        =   15
         Top             =   240
         Width           =   2775
         Begin MSDataListLib.DataCombo DcRuangan 
            Height          =   330
            Left            =   120
            TabIndex        =   16
            Top             =   240
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   582
            _Version        =   393216
            Text            =   ""
         End
      End
      Begin VB.Frame Frame4 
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
         Left            =   7920
         TabIndex        =   11
         Top             =   240
         Width           =   5775
         Begin VB.CommandButton cmdTampilkan 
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
            Left            =   5040
            TabIndex        =   4
            Top             =   240
            Width           =   615
         End
         Begin MSComCtl2.DTPicker dtpTglAwal 
            Height          =   375
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMMM yyyy"
            Format          =   106299395
            UpDown          =   -1  'True
            CurrentDate     =   38209
         End
         Begin MSComCtl2.DTPicker dtpTglAkhir 
            Height          =   375
            Left            =   2760
            TabIndex        =   3
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMMM yyyy"
            Format          =   106299395
            UpDown          =   -1  'True
            CurrentDate     =   38209
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "s/d"
            Height          =   210
            Left            =   2400
            TabIndex        =   12
            Top             =   315
            Width           =   255
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Status Terima"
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
         Left            =   3360
         TabIndex        =   10
         Top             =   240
         Width           =   4455
         Begin VB.OptionButton opbatalacc 
            Caption         =   "Batal ACC"
            Height          =   375
            Left            =   2880
            TabIndex        =   14
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton opbelumacc 
            Caption         =   "Belum ACC"
            Height          =   375
            Left            =   120
            TabIndex        =   0
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton opSudahacc 
            Caption         =   "Sudah ACC"
            Height          =   375
            Left            =   1560
            TabIndex        =   1
            Top             =   240
            Width           =   1335
         End
      End
      Begin MSDataGridLib.DataGrid dgInfoPesanBrg 
         Height          =   5535
         Left            =   120
         TabIndex        =   9
         Top             =   1200
         Width           =   13575
         _ExtentX        =   23945
         _ExtentY        =   9763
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
               LCID            =   1033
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
               LCID            =   1033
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
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   13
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
      Left            =   12000
      Picture         =   "frmInfoPengajuanCutiRuangan.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Visible         =   0   'False
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmInfoPengajuanCutiRuangan.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmInfoPengajuanCutiRuangan.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13095
   End
End
Attribute VB_Name = "frmInfoPengajuanCutiRuangan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim KDPegawai As String

Private Sub sp_VerifCuti(ByVal adoCommand As ADODB.Command)
Dim kodepegawaiinput As String
kodepegawaiinput = strIDPegawai
Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("IdPegawai", adVarChar, adParamInput, 10, kodepegawaiinput)
        .Parameters.Append .CreateParameter("KdPengajuanCuti", adVarChar, adParamInput, 10, txtkdpengajuan1.Text)
        .Parameters.Append .CreateParameter("CutiYangDiVerif", adInteger, adParamInput, 2, txtcutiyangdiverif1.Text)
        .Parameters.Append .CreateParameter("KeteranganVerif", adVarChar, adParamInput, 150, txtketeranganverif1.Text)
        
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.ADD_VerifCutiSDM"
        .CommandType = adCmdStoredProc
        .Execute
         

        MsgBox "Data Berasil di verif", vbCritical, "Informasi"
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam Verif data Pengajuan Cuti", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Verif_PengajuanCuti")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub
Private Sub sp_VerifCutitolak(ByVal adoCommand As ADODB.Command)
If txtcutiyangdiverif1.Text = "" Then
txtcutiyangdiverif1.Text = 0
End If
Dim kodepegawaiinput As String
kodepegawaiinput = strIDPegawai
Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("IdPegawai", adVarChar, adParamInput, 10, kodepegawaiinput)
        .Parameters.Append .CreateParameter("KdPengajuanCuti", adVarChar, adParamInput, 10, txtkdpengajuan1.Text)
        .Parameters.Append .CreateParameter("CutiYangDiVerif", adInteger, adParamInput, 2, txtcutiyangdiverif1.Text)
        .Parameters.Append .CreateParameter("KeteranganVerif", adVarChar, adParamInput, 150, txtketeranganverif1.Text)
        
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.ADD_VerifCutiSDMbatal"
        .CommandType = adCmdStoredProc
        .Execute
         MsgBox "Data berasil di verif (Batal Verif)", vbCritical, "Informasi"

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam Verif data Pengajuan Cuti", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Verif_PengajuanCuti(Tolak)")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub



Private Function ambilcuti() As Boolean
On Error GoTo hell
    With dgInfoPesanBrg
        If .Columns("VerifSDM").Value = "Sudah ACC" Or .Columns("VerifSDM").Value = "Batal ACC" Then
                MsgBox "Data Sudah di Verif", vbCritical, "Informasi"
        Exit Function
        End If
        If .ApproxCount = 0 Then Exit Function
        txtkdpengajuan1.Text = .Columns("KdPengajuanCuti").Value
        txtpegawai1.Text = .Columns("NamaLengkap").Value
        txttanggalpengajuan1 = .Columns("TanggalPengajuan").Value
        txtruangankerja1.Text = .Columns("NamaRuangan").Value
        txttanggalcuti1.Text = .Columns("tanggalCuti").Value
        txtcutiyangdiambil1.Text = .Columns("CutiYangDiAmbil").Value
        txtketerangan1.Text = .Columns("Keterangan").Value
'        KodePengajuanCuti = .Columns("KdPengajuanCuti").Value
        .Visible = True
        
''        DcJenisCuti.SetFocus
''        .Visible = False
    End With
    frverif.Visible = True
    txtcutiyangdiverif1.SetFocus
    
'   dcjeniscuti.SetFocus
'   frpegawai.Visible = False
'   Call subdgPengajuanCuti
'   cmdSimpan.Caption = "Edit"
'   cmdHapus.Visible = True
'   cmdTutup.Caption = "Batal"
'   cmdBatal.Visible = False
   
'    'sisacuti
'      strSQL2 = "select * from V_PengajuanCuti  where IdPegawai='" & KDPegawai & "'"
'        Call msubRecFO(rsa, strSQL2)
'    '-------
'    strSQL = "select sum(CutiYangDiAmbil) as jumlahcuti from V_PengajuanCuti  where IdPegawai='" & KDPegawai & "'"
'        Call msubRecFO(rs, strSQL)
'    If rsa.EOF = False Then
'        txtsisacuti.Text = (10 - (rs("jumlahcuti").Value))
'    Else
'        txtsisacuti.Text = 10
'    End If
'    '---------------
Exit Function
hell:
End Function

Private Sub subLoadDcSource()

strSQL = "select KdRuangan,NamaRuangan from Ruangan where StatusEnabled='1' order by NamaRuangan"
    Call msubDcSource(dcRuangan, rs, strSQL)
End Sub
'Public Sub subdgPengajuanCuti()
'    On Error GoTo Errload
'    Set rs = Nothing
'    strSQL = "SELECT * FROM V_PengajuanCuti WHERE IdPegawai='" & KDPegawai & "'" & _
'    " ORDER BY TanggalPengajuan"
'
'    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
'    Set dgJadwalKerja.DataSource = rs
'    With dgJadwalKerja
''        .Columns("KdShift").Width = 0
''        .Columns("Nama").Width = 2500
'        .Columns("IdPegawai").Width = 0
'        .Columns("Status").Width = 0
'        .Columns("KdJenisStatus").Width = 0
'    End With
'    Exit Sub
'    Set rs = Nothing
'Errload:
'    Call msubPesanError
'End Sub

Private Sub cmdCetak_Click()
'    On Error GoTo hell
'    mdTglAwal = dtpTglAwal.Value
'    mdTglAkhir = dtpTglAkhir.Value
'    If optBelum.Value = True Then
'        strCetak = "Belum"
'    Else
'        strCetak = "Sudah"
'    End If
'    vLaporan = ""
'    If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
'    frmCetakInfoPesanBarang.Show
'hell:
End Sub

Private Sub cmdTampilkan_Click()
Dim StatusAcc As String
If opbatalacc.Value = True Then
StatusAcc = "Batal ACC"
ElseIf opSudahacc.Value = True Then
StatusAcc = "Sudah ACC"
Else
StatusAcc = "Belum Di Periksa"
End If



strSQL = "SELECT KdPengajuanCuti, TanggalPengajuan, TanggalCuti, IdPegawai, NamaLengkap,JenisPegawai, NamaJabatan, NamaRuangan, JenisStatus as JenisCuti, CutiYangDiAmbil,Keterangan ,KeteranganVerifKaru as VerifKepalaRuangan, KeteranganVerifKasi as VerifKepalInstalasi, KeterangnVerifHRD as VerifSDM FROM V_PengajuanCuti  WHERE (IdPegawai Like '%" & txtCari.Text & "%' or NamaLengkap Like '%" & txtCari.Text & "%') and KeterangnVerifHRD = '" & StatusAcc & "' and KdRuanganKerja like '%" & dcRuangan.BoundText & "%' and TanggalPengajuan Between '" & Format(dtpTglAwal, "yyyy-mm-dd") & " ' and '" & Format(dtpTglAkhir, "yyyy-mm-dd") & "' ORDER BY TanggalPengajuan"
  
  
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenDynamic, adLockOptimistic
    Set dgInfoPesanBrg.DataSource = rs
    With dgInfoPesanBrg
'        .Columns(0).Width = 1900
'        .Columns(1).Width = 1200
'        .Columns(2).Width = 1900
'        .Columns(3).Width = 1200
'        .Columns(4).Width = 2700
'        .Columns(5).Width = 1000
'        .Columns(5).Alignment = dbgCenter
'        .Columns(6).Width = 1800
'        .Columns(7).Width = 1200
'        .Columns(8).Width = 0
    End With
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub Command1_Click()
Call sp_VerifCuti(dbcmd)
frverif.Visible = False
Call cmdTampilkan_Click
End Sub

Private Sub Command2_Click()
Call sp_VerifCutitolak(dbcmd)
frverif.Visible = False
Call cmdTampilkan_Click

End Sub

Private Sub Command3_Click()
frverif.Visible = False

End Sub

Private Sub dcRuangan_KeyPress(KeyAscii As Integer)
'   If KeyAscii = 13 Then dcIdPegawai.SetFocus

If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then
        If Len(Trim(dcRuangan.Text)) = 0 Then Exit Sub
        If dcRuangan.MatchedWithList = True Then Exit Sub
        Call msubRecFO(dbRst, "select KdRuangan,NamaRuangan from Ruangan where NamaRuangan LIKE '%" & dcRuangan.Text & "%' ")
        If dbRst.EOF = True Then Exit Sub
        dcRuangan.BoundText = dbRst(0).Value
        dcRuangan.Text = dbRst(1).Value
    End If
    Exit Sub
Errload:
    Call msubPesanError
End Sub

Private Sub dgInfoPesanBrg_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgInfoPesanBrg
    WheelHook.WheelHook dgInfoPesanBrg
End Sub

Private Sub dgInfoPesanBrg_DblClick()
If ambilcuti = True Then Exit Sub
End Sub

Private Sub dtpTglAkhir_Change()
    dtpTglAkhir.MaxDate = Now
End Sub

Private Sub dtpTglAkhir_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        opbelumacc.SetFocus
    End If
End Sub

Private Sub dtpTglAwal_Change()
    dtpTglAwal.MaxDate = Now
End Sub

Private Sub dtpTglAwal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        dtpTglAkhir.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    Call openConnection
    opbelumacc.Value = True
    dtpTglAkhir.Value = Now
    dtpTglAwal.Value = Now
    Call cmdTampilkan_Click
    Call subLoadDcSource

End Sub

Private Sub optBelum_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdTampilkan.SetFocus
    End If
End Sub

Private Sub txtCari_Change()
' If KeyAscii = 13 Then
        Call cmdTampilkan_Click
'    End If
End Sub

Private Sub txtcutiyangdiverif1_KeyPress(KeyAscii As Integer)
If Not (KeyAscii >= Asc("0") And KeyAscii <= Asc("9") Or KeyAscii = vbKeyBack Or KeyAscii = vbKeyReturn) Then KeyAscii = 0

End Sub
