VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash32_21_0_0_213.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmLaporanKartuIndeksPenyakitRJ 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Laporan Kartu Indeks Pasien Rujukan"
   ClientHeight    =   5715
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5490
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmLaporanKartuIndeksPenyakitRJ.frx":0000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   5490
   Begin VB.CommandButton cmdTutup 
      Caption         =   "Tutu&p"
      Height          =   495
      Left            =   3600
      TabIndex        =   3
      Top             =   4080
      Width           =   1455
   End
   Begin VB.CommandButton cmdCetak 
      Caption         =   "&Cetak"
      Height          =   495
      Left            =   240
      TabIndex        =   2
      Top             =   4080
      Width           =   1455
   End
   Begin VB.Frame fraPeriode 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      Left            =   0
      TabIndex        =   4
      Top             =   960
      Width           =   5415
      Begin VB.Frame Frame3 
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
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   5055
         Begin MSComCtl2.DTPicker dtpAwal 
            Height          =   375
            Left            =   120
            TabIndex        =   0
            Top             =   240
            Width           =   4815
            _ExtentX        =   8493
            _ExtentY        =   661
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
            CustomFormat    =   "yyyy"
            Format          =   67436547
            UpDown          =   -1  'True
            CurrentDate     =   38373
         End
         Begin MSComCtl2.DTPicker dtpAkhir 
            Height          =   375
            Left            =   2760
            TabIndex        =   1
            Top             =   240
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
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
            CustomFormat    =   "dd MMM yyyy HH:mm"
            Format          =   67436547
            UpDown          =   -1  'True
            CurrentDate     =   38373
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "s/d"
            Height          =   210
            Left            =   2400
            TabIndex        =   6
            Top             =   360
            Visible         =   0   'False
            Width           =   255
         End
      End
      Begin MSDataListLib.DataCombo dcRuangan 
         Height          =   405
         Left            =   240
         TabIndex        =   8
         Top             =   1440
         Width           =   4935
         _ExtentX        =   8705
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
      Begin MSDataListLib.DataCombo DcDiagnosa 
         Height          =   360
         Left            =   240
         TabIndex        =   10
         Top             =   2160
         Width           =   4935
         _ExtentX        =   8705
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
      Begin VB.Label Label2 
         Caption         =   "Nama Ruangan"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   1335
      End
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   7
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
      Picture         =   "frmLaporanKartuIndeksPenyakitRJ.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   3600
      Picture         =   "frmLaporanKartuIndeksPenyakitRJ.frx":368B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmLaporanKartuIndeksPenyakitRJ.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9495
   End
End
Attribute VB_Name = "frmLaporanKartuIndeksPenyakitRJ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdCetak_Click()
    On Error GoTo hell
    Dim pesan As VbMsgBoxResult
    mstrFilter = ""

    Call getData

    mdTglAwal = Format(dtpAwal, "YYYY-MMMM")
'    mdTglAkhir = dtpAkhir.Value

    Set rs = Nothing
    Call msubRecFO(rs, strSQL)
    If rs.EOF = True Then MsgBox "Data Tidak Ada", vbExclamation, "Validasi": Exit Sub

    pesan = MsgBox("Apakah anda ingin langsung mencetak laporan? " & vbNewLine & "Pilih No jika ingin ditampilkan terlebih dahulu ", vbQuestion + vbYesNo, "Konfirmasi")
    vLaporan = ""
    If pesan = vbYes Then vLaporan = "Print"

    Set frmCetakLaporanIndkesPenyakitRJ = Nothing
    frmCetakLaporanIndkesPenyakitRJ.Show
hell:

'Call msubPesanError

End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

'Private Sub DcDiagnosa_Change()
'Call dcDiagnosa_KeyPress(key13)
'End Sub

Private Sub dcDiagnosa_KeyPress(KeyAscii As Integer)
 If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then
        If dcDiagnosa.MatchedWithList = True Then dcDiagnosa.SetFocus
        strSQL = "select distinct KdDiagnosa, diagnosautama from V_IndeksPenyakit WHERE (diagnosautama LIKE '%" & dcDiagnosa.Text & "%') order by diagnosautama ASC "
        Call msubRecFO(rs, strSQL)
        
        If rs.EOF = True Then Exit Sub
        dcDiagnosa.BoundText = rs(0).Value
        dcDiagnosa.Text = rs(1).Value
    End If
End Sub

Private Sub dcRuangan_KeyPress(KeyAscii As Integer)
 On Error GoTo errLoad
If KeyAscii = 13 Then
   
    strSQL = "SELECT kdRuangan, NamaRuangan FROM Ruangan WHERE StatusEnabled=1 and KdInstalasi ='02' and namaRuangan like '%" & dcRuangan.Text & "%'"
    Call msubRecFO(dbRst, strSQL)
    If dbRst.EOF = False Then dcRuangan.BoundText = dbRst(0)
   
    
End If
errLoad:
End Sub

Private Sub Form_Load()

    On Error GoTo errFormLoad
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)

    dtpAwal.Value = Format(Now, "dd MM yyyy 23:59")
'    dtpAkhir.Value = Format(Now, "dd MMMM yyyy 23:59")
    
   'allz o112016
    strSQL = "SELECT kdRuangan, NamaRuangan FROM Ruangan WHERE StatusEnabled=1 and KdInstalasi ='02' and kdruangan= '" & mstrKdRuangan & "' "
    Call msubDcSource(dcRuangan, dbRst, strSQL)
    Call msubDcSource(dcDiagnosa, rs, "select distinct KdDiagnosa, diagnosautama from V_IndeksPenyakit WHERE (diagnosautama LIKE '%" & dcDiagnosa.Text & "%') order by diagnosautama ASC ")

    If dbRst.EOF = False Then dcRuangan.BoundText = dbRst(0)

    Exit Sub
errFormLoad:
    msubPesanError
End Sub


Public Sub getData()
    On Error GoTo errorLoad

strSQL = "SELECT      NamaRuangan, NoCM, TglMasuk, Baru, Lama, Laki, Perempuan, K_1 as K_1, U2_4 as U1_4, U5_14 as U5_14, U15_24 as U15_24, U25_44 as U25_44, " & _
         " U45_64 as U45_64, U65lebih as U65lebih, NamaPelayanan, NamaLengkap, diagnosautama, diagnosatambahan, sum(Meninggal) as Meninggal, Alamat, NamaPenjamin, Ket" & _
         "  FROM         V_IndeksPenyakit  where thnTglMasuk='" & Format(dtpAwal.Value, "YYYY") & "' and KdRuangan='" & dcRuangan.BoundText & "'and KdDiagnosa='" & dcDiagnosa.BoundText & "'" & _
         "  group by  NamaRuangan, NoCM, Baru, Lama, Laki, K_1,U2_4,U5_14,U15_24,U25_44,U45_64,U65lebih,Perempuan, TglMasuk, NamaLengkap, diagnosautama, diagnosatambahan, Alamat, NamaPelayanan, NamaPenjamin, Ket"

'strSQL = "exec [dbo].[coba_coba] '" & Format((dtpAwal.Value), "yyyy-mm-dd hh:mm:00:00") & "','" & Format((dtpAwal.Value), "yyyy-mm-dd hh:mm:00:00") & "','I15.2'"

    Exit Sub
errorLoad:
    Call msubPesanError
End Sub




