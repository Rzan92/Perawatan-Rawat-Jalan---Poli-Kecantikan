VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmLaporanHistoryStokNonMedis 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Kartu Stok"
   ClientHeight    =   4815
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7020
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmLaporanHistoryStokNonMedis.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4815
   ScaleWidth      =   7020
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   0
      TabIndex        =   1
      Top             =   3960
      Width           =   6975
      Begin VB.CommandButton cmdCetak 
         Caption         =   "Cetak"
         Height          =   495
         Left            =   3000
         TabIndex        =   8
         Top             =   240
         Width           =   1815
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutup"
         Height          =   495
         Left            =   4920
         TabIndex        =   7
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2895
      Left            =   0
      TabIndex        =   0
      Top             =   1080
      Width           =   6975
      Begin VB.Frame Frame4 
         Height          =   1695
         Left            =   120
         TabIndex        =   6
         Top             =   1080
         Width           =   6615
         Begin MSDataListLib.DataCombo dcRuangan 
            Height          =   315
            Left            =   120
            TabIndex        =   9
            Top             =   480
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcNamaBarang 
            Height          =   315
            Left            =   120
            TabIndex        =   11
            Top             =   1200
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
         End
         Begin VB.Label Label4 
            Caption         =   "Nama Barang"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   960
            Width           =   1815
         End
         Begin VB.Label Label3 
            Caption         =   "Ruangan"
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Periode"
         Height          =   855
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   6615
         Begin MSComCtl2.DTPicker dtpAkhir 
            Height          =   375
            Left            =   3600
            TabIndex        =   5
            Top             =   360
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMMM yyyy"
            Format          =   141426691
            UpDown          =   -1  'True
            CurrentDate     =   42045
         End
         Begin MSComCtl2.DTPicker dtpAwal 
            Height          =   375
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMMM yyyy"
            Format          =   141426691
            UpDown          =   -1  'True
            CurrentDate     =   42045
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "s / d"
            Height          =   255
            Left            =   2880
            TabIndex        =   4
            Top             =   480
            Width           =   735
         End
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
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmLaporanHistoryStokNonMedis.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   5160
      Picture         =   "frmLaporanHistoryStokNonMedis.frx":368B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmLaporanHistoryStokNonMedis.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   5535
   End
End
Attribute VB_Name = "frmLaporanHistoryStokNonMedis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCetak_Click()
On Error GoTo errLoad
    strNamaBarang = dcNamaBarang.Text
    Set rs = Nothing
    strSQL = "Select  NoTransaksi, TglTransaksi, TglInput,  KdRuangan,KdBarang, SaldoAwal, JmlMasuk, JmlKeluar,SaldoAkhir, StatusTransaksi,Transaksi, " & _
             " Updater,Keterangan, NamaRuangan, Petugas, NamaBarang from V_HistoryStokNonMedis  Where TglInput between '" & Format(dtpAwal, "yyyy/MM/dd 00:00:00") & "' and '" & Format(dtpAkhir, "yyyy/MM/dd 23:59:59") & "' " & _
             "AND NamaRuangan = '" & dcRuangan.Text & "' and KdBarang = '" & dcNamaBarang.BoundText & "' order by TglInput" 'order by TglTransaksi "
    Call msubRecFO(rs, strSQL)
    
    If rs.EOF = True Then
        MsgBox "Tidak ada data", vbInformation, "Validasi"
        Exit Sub
    End If
    vLaporan = ""
    If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
    frmCetakHistoryStokNonMedis.NamaR = dcRuangan.Text
    frmCetakHistoryStokNonMedis.Show
            
Exit Sub
errLoad:
    Call msubPesanError
'    Resume 0
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dcNamaBarang_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 13 Then
'        Call msubDcSource(dcNamaBarang, rs, "Select KdBarang,NamaBarang From MasterBarang where StatusEnabled=1 and namabarang like '%" & dcNamaBarang.Text & "%' or  StatusEnabled=1 and kdbarang like '%" & dcNamaBarang.Text & "%'") '000010944
'        If rs.RecordCount > 0 Then dcNamaBarang.BoundText = rs(0): dcNamaBarang.Text = rs(1)
'
'        cmdCetak.SetFocus
'    End If

    If KeyCode = 13 Then
        If Len(Trim(dcNamaBarang.Text)) = 0 Then cmdCetak.SetFocus: Exit Sub 'fgData.SetFocus: Exit Sub
        If dcNamaBarang.MatchedWithList = True Then cmdCetak.SetFocus 'fgData.SetFocus
        strSQL = "Select KdBarang,NamaBarang From MasterBarang where StatusEnabled=1 and namabarang like '%" & dcNamaBarang.Text & "%' or  StatusEnabled=1 and kdbarang like '%" & dcNamaBarang.BoundText & "%'"
        Call msubRecFO(rs, strSQL)
        If rs.EOF = True Then Exit Sub
        dcNamaBarang.BoundText = rs(0).Value
        dcNamaBarang.Text = rs(1).Value
        
        cmdCetak.SetFocus
    End If

End Sub

Private Sub dcRuangan_GotFocus()
    Call msubDcSource(dcRuangan, rs, "Select KdRuangan,NamaRuangan From Ruangan where KdRuangan='" & mstrKdRuangan & "' And StatusEnabled=1")
End Sub

Private Sub dcRuangan_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Call msubDcSource(dcRuangan, rs, "Select KdRuangan,NamaRuangan From Ruangan where KdRuangan='" & mstrKdRuangan & "' And StatusEnabled=1 and namaruangan like '%" & dcRuangan.Text & "%'")
        If rs.RecordCount > 0 Then dcRuangan.BoundText = rs(0): dcRuangan.Text = rs(1)
    End If
End Sub

Private Sub dcRuangan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dcNamaBarang.SetFocus: Exit Sub
End Sub

Private Sub Form_Load()
On Error GoTo errLoad
    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    
    dtpAwal.Value = Now
    dtpAkhir.Value = Now
    
    Call dcSource
    dcRuangan.BoundText = mstrKdRuangan
Exit Sub
errLoad:
    Call msubPesanError
End Sub
Private Sub dcSource()
On Error Resume Next

    Call msubDcSource(dcRuangan, rs, "Select KdRuangan,NamaRuangan From Ruangan where kdruangan='" & mstrKdRuangan & "' And StatusEnabled=1 order by NamaRuangan")
    Call msubDcSource(dcNamaBarang, rs, "Select KdBarang,NamaBarang From MasterBarangNonMedis where StatusEnabled=1 Order By NamaBarang")
    
Exit Sub
End Sub
