VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form frmDaftarDokumenRekamMedisPasienA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Daftar Dokumen Rekam Medis Pasien"
   ClientHeight    =   9120
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   16935
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDaftarDokumenRekamMedisPasienA.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9120
   ScaleWidth      =   16935
   Begin VB.Frame fraRuangan 
      Height          =   1215
      Left            =   10440
      TabIndex        =   34
      Top             =   7320
      Visible         =   0   'False
      Width           =   3255
      Begin VB.CommandButton cmdSelesai 
         Caption         =   "&Selesai"
         Height          =   375
         Left            =   120
         TabIndex        =   36
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton cmdBatal 
         Caption         =   "Batal"
         Height          =   375
         Left            =   1680
         TabIndex        =   35
         Top             =   720
         Width           =   1455
      End
      Begin MSDataListLib.DataCombo dcRuanganTujuan 
         Height          =   330
         Left            =   120
         TabIndex        =   37
         Top             =   360
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.Label Label5 
         Caption         =   "Ruangan Tujuan:"
         Height          =   255
         Left            =   120
         TabIndex        =   38
         Top             =   120
         Width           =   3015
      End
   End
   Begin VB.Frame Frame2 
      Height          =   840
      Left            =   0
      TabIndex        =   16
      Top             =   8280
      Width           =   4575
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "F1 - Cetak"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Visible         =   0   'False
         Width           =   4335
      End
   End
   Begin VB.Frame fraCari 
      Caption         =   "Cari Pasien (Nama, No. RM, atau Ruangan)"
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
      Left            =   4680
      TabIndex        =   15
      Top             =   8280
      Width           =   12255
      Begin VB.CommandButton cmdKirim 
         Caption         =   "&Kirim Dokumen"
         Height          =   495
         Left            =   7440
         TabIndex        =   20
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdTerima 
         Caption         =   "&Terima Dokumen"
         Height          =   495
         Left            =   9000
         TabIndex        =   22
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox txtParameter 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   3495
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   10560
         TabIndex        =   11
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdKirimTerima 
         Caption         =   "&Kirim dan Terima"
         Height          =   495
         Left            =   10200
         TabIndex        =   10
         Top             =   240
         Visible         =   0   'False
         Width           =   1935
      End
   End
   Begin VB.Frame fraDaftar 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7215
      Left            =   0
      TabIndex        =   12
      Top             =   1080
      Width           =   16935
      Begin MSComctlLib.ListView lsvDokumen 
         Height          =   5175
         Left            =   120
         TabIndex        =   27
         Top             =   1080
         Width           =   16695
         _ExtentX        =   29448
         _ExtentY        =   9128
         View            =   3
         Arrange         =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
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
         NumItems        =   15
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "No. Pendaftaran"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "No. RM"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Nama Pasien"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "JK"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Ruangan Pelayanan"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Tgl. Masuk"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Tgl. Pulang"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "Tgl. Kirim"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   8
            Text            =   "Tgl. Terima"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   9
            Text            =   "Ruangan Pengirim"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   10
            Text            =   "User Pengirim"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   11
            Text            =   "Ruangan Tujuan"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(13) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   12
            Text            =   "User Penerima"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(14) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   13
            Text            =   "KdRuanganPelayanan"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(15) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   14
            Text            =   "KdRuanganTujuan"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.Frame fraOptionButton 
         Height          =   975
         Left            =   1440
         TabIndex        =   28
         Top             =   6240
         Width           =   12735
         Begin VB.OptionButton optBlmKirimR 
            BackColor       =   &H80000004&
            Caption         =   "Dok. Ruangan"
            Height          =   615
            Left            =   4800
            TabIndex        =   33
            Top             =   240
            Width           =   2415
         End
         Begin VB.OptionButton optSdhTerimaRLain 
            BackColor       =   &H80000004&
            Caption         =   "Dok. Sudah diterima Ruangan tujuan"
            Height          =   615
            Left            =   10080
            TabIndex        =   32
            Top             =   240
            Width           =   2535
         End
         Begin VB.OptionButton optSdhKirimBlmTerimaRLain 
            BackColor       =   &H80000004&
            Caption         =   "Dok. Sudah dikirim dan belum diterima Ruangan tujuan"
            Height          =   615
            Left            =   7320
            TabIndex        =   31
            Top             =   240
            Width           =   2655
         End
         Begin VB.OptionButton optSdhKirimRLainBlmTerima 
            BackColor       =   &H80000004&
            Caption         =   "Dok. Sudah dikirim Ruangan lain dan belum diterima"
            Height          =   615
            Left            =   2280
            TabIndex        =   30
            Top             =   240
            Width           =   2415
         End
         Begin VB.OptionButton optBlmKirimRlain 
            BackColor       =   &H80000004&
            Caption         =   "Dok. Belum dikirim Ruangan lain"
            Height          =   615
            Left            =   120
            TabIndex        =   29
            Top             =   240
            Value           =   -1  'True
            Width           =   2055
         End
      End
      Begin VB.TextBox txtJmlData 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   15720
         TabIndex        =   26
         Text            =   "50"
         Top             =   6375
         Width           =   1095
      End
      Begin VB.CheckBox chkPilihSemua 
         Caption         =   "Pilih Semua"
         Height          =   220
         Left            =   120
         TabIndex        =   24
         Top             =   6360
         Width           =   2055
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
         Left            =   6360
         TabIndex        =   13
         Top             =   240
         Width           =   10455
         Begin VB.OptionButton optTglTerima 
            Caption         =   "TglTerima"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3360
            TabIndex        =   5
            Top             =   360
            Width           =   1095
         End
         Begin VB.OptionButton optTglKirim 
            Caption         =   "TglKirim"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2400
            TabIndex        =   4
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton optTglPulang 
            Caption         =   "TglPulang"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1320
            TabIndex        =   3
            Top             =   360
            Width           =   1095
         End
         Begin VB.OptionButton optTglMasuk 
            Caption         =   "TglMasuk"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   2
            Top             =   360
            Value           =   -1  'True
            Width           =   1095
         End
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
            Left            =   9600
            TabIndex        =   8
            Top             =   240
            Width           =   735
         End
         Begin MSComCtl2.DTPicker dtpAwal 
            Height          =   375
            Left            =   4680
            TabIndex        =   6
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy HH:mm"
            Format          =   152109059
            CurrentDate     =   38212
         End
         Begin MSComCtl2.DTPicker dtpAkhir 
            Height          =   375
            Left            =   7320
            TabIndex        =   7
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy HH:mm"
            Format          =   152109059
            CurrentDate     =   38212
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "s/d"
            Height          =   210
            Left            =   6960
            TabIndex        =   14
            Top             =   315
            Width           =   255
         End
      End
      Begin MSDataListLib.DataCombo dcRuangPelayanan 
         Height          =   330
         Left            =   120
         TabIndex        =   0
         Top             =   600
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcRuanganPengirim 
         Height          =   330
         Left            =   3360
         TabIndex        =   1
         Top             =   600
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Jml. Maks. Data:"
         Height          =   210
         Left            =   14280
         TabIndex        =   25
         Top             =   6360
         Width           =   1320
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Ruangan Pengirim"
         Height          =   210
         Left            =   3360
         TabIndex        =   19
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Ruangan Pelayanan"
         Height          =   210
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   1575
      End
   End
   Begin MSComCtl2.DTPicker dtpTglKirim 
      Height          =   375
      Left            =   2520
      TabIndex        =   21
      Top             =   600
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy HH:mm"
      Format          =   152371203
      UpDown          =   -1  'True
      CurrentDate     =   38212
   End
   Begin MSComCtl2.DTPicker dtpTglTerima 
      Height          =   375
      Left            =   4680
      TabIndex        =   23
      Top             =   600
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy HH:mm"
      Format          =   151519235
      UpDown          =   -1  'True
      CurrentDate     =   38212
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   15120
      Picture         =   "frmDaftarDokumenRekamMedisPasienA.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmDaftarDokumenRekamMedisPasienA.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmDaftarDokumenRekamMedisPasienA.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   15135
   End
End
Attribute VB_Name = "frmDaftarDokumenRekamMedisPasienA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim iData_LV As Integer
Dim LI_LV As ListItem
Dim iData As Integer
Dim iData_NP As String
Dim iData_NRM As String
Dim iData_KDRTujuan As String
Dim stFilter As String

Sub DC()
Call msubDcSource(dcRuangPelayanan, rs, "SELECT KdRuangan , NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled = '1' AND NamaRuangan LIKE '%" & dcRuangPelayanan.Text & "%' ORDER BY KdInstalasi DESC")
Call msubDcSource(dcRuanganPengirim, rs, "SELECT KdRuangan , NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled = '1' AND NamaRuangan LIKE '%" & dcRuanganPengirim.Text & "%' ORDER BY KdInstalasi DESC")
Call msubDcSource(dcRuanganTujuan, rs, "SELECT KdRuangan , NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled = '1' AND NamaRuangan LIKE '%" & dcRuanganTujuan.Text & "%' AND KdRuangan <> '" & mstrKdRuangan & "' ORDER BY KdInstalasi DESC")
End Sub

Private Sub cmdbatal_Click()
fraRuangan.Visible = False
fraDaftar.Enabled = True
cmdKirim.Enabled = True
End Sub

Private Sub cmdSelesai_Click()
On Error GoTo ERRFix
If dcRuanganTujuan.MatchedWithList = True Then
    Dim i As Integer
    If iData_LV <> 0 Then
        For i = 1 To lsvDokumen.ListItems.Count
            If lsvDokumen.ListItems(i).Checked = True Then
'                If lsvDokumen.ListItems(i).SubItems(7) = "" Then
                    iData_NP = lsvDokumen.ListItems(i).Text
                    iData_NRM = lsvDokumen.ListItems(i).SubItems(1)
                    iData_KDRTujuan = dcRuanganTujuan.BoundText
                    Call sp_KirimDokumenRekamMedis(dbcmd)
'                End If
            End If
        Next
    End If
    Call cmdCari_Click
Else
    MsgBox "Silahkan pilih Ruangan Tujuan", vbCritical, "Medifirst2000"
    Exit Sub
End If
Call cmdbatal_Click
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Sub dcRuangPelayanan_Change()
If dcRuangPelayanan.MatchedWithList = False Then
    Call msubDcSource(dcRuangPelayanan, rs, "SELECT KdRuangan , NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled = '1' AND NamaRuangan LIKE '%" & dcRuangPelayanan.Text & "%' ORDER BY KdInstalasi DESC")
Else
    stFilter = stFilter & " AND KdRuanganPelayanan LIKE '%" & dcRuangPelayanan.BoundText & "%'"
End If
End Sub

Sub dcRuanganPengirim_Change()
If dcRuanganPengirim.MatchedWithList = False Then
    Call msubDcSource(dcRuanganPengirim, rs, "SELECT KdRuangan , NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled = '1' AND NamaRuangan LIKE '%" & dcRuanganPengirim.Text & "%' ORDER BY KdInstalasi DESC")
Else
    stFilter = stFilter & " AND KdRuanganPengirim LIKE '%" & dcRuanganPengirim.BoundText & "%'"
End If
End Sub

Sub dcRuanganTujuan_Change()
If dcRuanganTujuan.MatchedWithList = False Then Call msubDcSource(dcRuanganTujuan, rs, "SELECT KdRuangan , NamaRuangan FROM dbo.Ruangan WHERE StatusEnabled = '1' AND NamaRuangan LIKE '%" & dcRuanganTujuan.Text & "%' AND KdRuangan <> '" & mstrKdRuangan & "' ORDER BY KdInstalasi DESC")
End Sub

Sub PilihSemua()
If iData_LV <> 0 Then
    If chkPilihSemua.Value = 1 Then
        If MsgBox("Apakah ingin menandai semua?", vbYesNo + vbQuestion, "Medifirst2000") = vbNo Then Exit Sub
        For iData = 1 To lsvDokumen.ListItems.Count
            If lsvDokumen.ListItems(iData).Checked = False Then
                lsvDokumen.ListItems(iData).Checked = True
            End If
        Next
    ElseIf chkPilihSemua.Value = 0 Then
        If MsgBox("Apakah ingin menghilangkan tanda?", vbYesNo + vbExclamation, "Medifirst2000") = vbNo Then Exit Sub
        For iData = 1 To lsvDokumen.ListItems.Count
            If lsvDokumen.ListItems(iData).Checked = True Then
                lsvDokumen.ListItems(iData).Checked = False
            End If
        Next
    End If
End If
End Sub

Sub BelumKirimRLain()
On Error GoTo ERRFix
iData_LV = 0
Set rs = Nothing
strSQL = "SELECT DISTINCT TOP " & txtJmlData.Text & " NoPendaftaran, NoCM, NamaPasien, JK, RuanganPelayanan, TglMasuk, TglPulang, TglKirim, TglTerima, RuanganPengirim, KeteranganKirim, UserPengirim, RuanganTujuan, KeteranganTerima, UserPenerima, KdRuanganPelayanan, KdRuanganTujuan FROM V_DokumenRekamMedisPasien " & _
            "WHERE (NamaPasien LIKE '%" & txtParameter.Text & "%' OR NoCM LIKE '%" & txtParameter.Text & "%' OR RuanganPelayanan LIKE '%" & txtParameter.Text & "%') " & _
            "AND (TglKirim IS NULL) " & _
            "AND (KdRuanganPelayanan = '" & mstrKdRuangan & "' OR KdRuanganTujuan = '" & mstrKdRuangan & "')" & stFilter & mstrFilter
Call msubRecFO(rs, strSQL)
lsvDokumen.ListItems.Clear
Do While Not rs.EOF
    Set LI_LV = lsvDokumen.ListItems.Add(, , IIf(IsNull(rs("NoPendaftaran")) = True, "", rs("NoPendaftaran")))
        LI_LV.SubItems(1) = rs("NoCM")
        LI_LV.SubItems(2) = rs("NamaPasien")
        LI_LV.SubItems(3) = rs("JK")
        LI_LV.SubItems(4) = rs("RuanganPelayanan")
        LI_LV.SubItems(5) = rs("TglMasuk")
        LI_LV.SubItems(6) = IIf(IsNull(rs("TglPulang")) = True, "", rs("TglPulang").Value)
        LI_LV.SubItems(7) = IIf(IsNull(rs("TglKirim")) = True, "", rs("TglKirim").Value)
        LI_LV.SubItems(8) = IIf(IsNull(rs("TglTerima")) = True, "", rs("TglTerima").Value)
        LI_LV.SubItems(9) = IIf(IsNull(rs("RuanganPengirim")) = True, "", rs("RuanganPengirim").Value)
        LI_LV.SubItems(10) = IIf(IsNull(rs("UserPengirim")) = True, "", rs("UserPengirim").Value)
        LI_LV.SubItems(11) = IIf(IsNull(rs("RuanganTujuan")) = True, "", rs("RuanganTujuan").Value)
        LI_LV.SubItems(12) = IIf(IsNull(rs("UserPenerima")) = True, "", rs("UserPenerima").Value)
        LI_LV.SubItems(13) = IIf(IsNull(rs("KdRuanganPelayanan")) = True, "", rs("KdRuanganPelayanan").Value)
        LI_LV.SubItems(14) = IIf(IsNull(rs("KdRuanganTujuan")) = True, "", rs("KdRuanganTujuan").Value)
        rs.MoveNext
        iData_LV = iData_LV + 1
Loop
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Sub SudahKirimRLainBelumTerima()
On Error GoTo ERRFix
iData_LV = 0
Set rs = Nothing
strSQL = "SELECT DISTINCT TOP " & txtJmlData.Text & " NoPendaftaran, NoCM, NamaPasien, JK, RuanganPelayanan, TglMasuk, TglPulang, TglKirim, TglTerima, RuanganPengirim, KeteranganKirim, UserPengirim, RuanganTujuan, KeteranganTerima, UserPenerima, KdRuanganPelayanan, KdRuanganTujuan FROM V_DokumenRekamMedisPasien " & _
            "WHERE (NamaPasien LIKE '%" & txtParameter.Text & "%' OR NoCM LIKE '%" & txtParameter.Text & "%' OR RuanganPelayanan LIKE '%" & txtParameter.Text & "%') " & _
            "AND (TglKirim IS NOT NULL) " & _
            "AND (TglTerima IS NULL) " & _
            "AND (KdRuanganTujuan = '" & mstrKdRuangan & "') " & stFilter & mstrFilter
Call msubRecFO(rs, strSQL)
lsvDokumen.ListItems.Clear
Do While Not rs.EOF
    Set LI_LV = lsvDokumen.ListItems.Add(, , IIf(IsNull(rs("NoPendaftaran")) = True, "", rs("NoPendaftaran")))
        LI_LV.SubItems(1) = rs("NoCM")
        LI_LV.SubItems(2) = rs("NamaPasien")
        LI_LV.SubItems(3) = rs("JK")
        LI_LV.SubItems(4) = rs("RuanganPelayanan")
        LI_LV.SubItems(5) = rs("TglMasuk")
        LI_LV.SubItems(6) = IIf(IsNull(rs("TglPulang")) = True, "", rs("TglPulang"))
        LI_LV.SubItems(7) = IIf(IsNull(rs("TglKirim")) = True, "", rs("TglKirim"))
        LI_LV.SubItems(8) = IIf(IsNull(rs("TglTerima")) = True, "", rs("TglTerima"))
        LI_LV.SubItems(9) = IIf(IsNull(rs("RuanganPengirim")) = True, "", rs("RuanganPengirim"))
        LI_LV.SubItems(10) = IIf(IsNull(rs("UserPengirim")) = True, "", rs("UserPengirim"))
        LI_LV.SubItems(11) = IIf(IsNull(rs("RuanganTujuan")) = True, "", rs("RuanganTujuan"))
        LI_LV.SubItems(12) = IIf(IsNull(rs("UserPenerima")) = True, "", rs("UserPenerima"))
        LI_LV.SubItems(13) = IIf(IsNull(rs("KdRuanganPelayanan")) = True, "", rs("KdRuanganPelayanan").Value)
        LI_LV.SubItems(14) = IIf(IsNull(rs("KdRuanganTujuan")) = True, "", rs("KdRuanganTujuan").Value)
        rs.MoveNext
        iData_LV = iData_LV + 1
Loop
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Sub BelumKirimR()
On Error GoTo ERRFix
iData_LV = 0
Set rs = Nothing
strSQL = "SELECT DISTINCT TOP " & txtJmlData.Text & " NoPendaftaran, NoCM, NamaPasien, JK, RuanganPelayanan, TglMasuk, TglPulang, TglKirim, TglTerima, RuanganPengirim, KeteranganKirim, UserPengirim, RuanganTujuan, KeteranganTerima, UserPenerima, KdRuanganPelayanan, KdRuanganTujuan FROM V_DokumenRekamMedisPasien " & _
            "WHERE (NamaPasien LIKE '%" & txtParameter.Text & "%' OR NoCM LIKE '%" & txtParameter.Text & "%' OR RuanganPelayanan LIKE '%" & txtParameter.Text & "%') " & _
            "AND (KdRuanganPengirim <> '" & mstrKdRuangan & "') " & _
            "AND (KdRuanganPelayanan = '" & mstrKdRuangan & "' OR KdRuanganTujuan = '" & mstrKdRuangan & "') " & stFilter & mstrFilter
Call msubRecFO(rs, strSQL)
lsvDokumen.ListItems.Clear
Do While Not rs.EOF
    Set LI_LV = lsvDokumen.ListItems.Add(, , IIf(IsNull(rs("NoPendaftaran")) = True, "", rs("NoPendaftaran")))
        LI_LV.SubItems(1) = rs("NoCM")
        LI_LV.SubItems(2) = rs("NamaPasien")
        LI_LV.SubItems(3) = rs("JK")
        LI_LV.SubItems(4) = rs("RuanganPelayanan")
        LI_LV.SubItems(5) = rs("TglMasuk")
        LI_LV.SubItems(6) = IIf(IsNull(rs("TglPulang")) = True, "", rs("TglPulang"))
        LI_LV.SubItems(7) = IIf(IsNull(rs("TglKirim")) = True, "", rs("TglKirim"))
        LI_LV.SubItems(8) = IIf(IsNull(rs("TglTerima")) = True, "", rs("TglTerima"))
        LI_LV.SubItems(9) = IIf(IsNull(rs("RuanganPengirim")) = True, "", rs("RuanganPengirim"))
        LI_LV.SubItems(10) = IIf(IsNull(rs("UserPengirim")) = True, "", rs("UserPengirim"))
        LI_LV.SubItems(11) = IIf(IsNull(rs("RuanganTujuan")) = True, "", rs("RuanganTujuan"))
        LI_LV.SubItems(12) = IIf(IsNull(rs("UserPenerima")) = True, "", rs("UserPenerima"))
        LI_LV.SubItems(13) = IIf(IsNull(rs("KdRuanganPelayanan")) = True, "", rs("KdRuanganPelayanan").Value)
        LI_LV.SubItems(14) = IIf(IsNull(rs("KdRuanganTujuan")) = True, "", rs("KdRuanganTujuan").Value)
        rs.MoveNext
        iData_LV = iData_LV + 1
Loop
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Sub SudahKirimBelumTerimaRLain()
On Error GoTo ERRFix
iData_LV = 0
Set rs = Nothing
strSQL = "SELECT DISTINCT TOP " & txtJmlData.Text & " NoPendaftaran, NoCM, NamaPasien, JK, RuanganPelayanan, TglMasuk, TglPulang, TglKirim, TglTerima, RuanganPengirim, KeteranganKirim, UserPengirim, RuanganTujuan, KeteranganTerima, UserPenerima, KdRuanganPelayanan, KdRuanganTujuan FROM V_DokumenRekamMedisPasien " & _
            "WHERE (NamaPasien LIKE '%" & txtParameter.Text & "%' OR NoCM LIKE '%" & txtParameter.Text & "%' OR RuanganPelayanan LIKE '%" & txtParameter.Text & "%') " & _
            "AND (TglKirim IS NOT NULL) " & _
            "AND (TglTerima IS NULL) " & _
            "AND (KdRuanganPengirim = '" & mstrKdRuangan & "') " & stFilter & mstrFilter
Call msubRecFO(rs, strSQL)
lsvDokumen.ListItems.Clear
Do While Not rs.EOF
    Set LI_LV = lsvDokumen.ListItems.Add(, , IIf(IsNull(rs("NoPendaftaran")) = True, "", rs("NoPendaftaran")))
        LI_LV.SubItems(1) = rs("NoCM")
        LI_LV.SubItems(2) = rs("NamaPasien")
        LI_LV.SubItems(3) = rs("JK")
        LI_LV.SubItems(4) = rs("RuanganPelayanan")
        LI_LV.SubItems(5) = rs("TglMasuk")
        LI_LV.SubItems(6) = IIf(IsNull(rs("TglPulang")) = True, "", rs("TglPulang"))
        LI_LV.SubItems(7) = IIf(IsNull(rs("TglKirim")) = True, "", rs("TglKirim"))
        LI_LV.SubItems(8) = IIf(IsNull(rs("TglTerima")) = True, "", rs("TglTerima"))
        LI_LV.SubItems(9) = IIf(IsNull(rs("RuanganPengirim")) = True, "", rs("RuanganPengirim"))
        LI_LV.SubItems(10) = IIf(IsNull(rs("UserPengirim")) = True, "", rs("UserPengirim"))
        LI_LV.SubItems(11) = IIf(IsNull(rs("RuanganTujuan")) = True, "", rs("RuanganTujuan"))
        LI_LV.SubItems(12) = IIf(IsNull(rs("UserPenerima")) = True, "", rs("UserPenerima"))
        LI_LV.SubItems(13) = IIf(IsNull(rs("KdRuanganPelayanan")) = True, "", rs("KdRuanganPelayanan").Value)
        LI_LV.SubItems(14) = IIf(IsNull(rs("KdRuanganTujuan")) = True, "", rs("KdRuanganTujuan").Value)
        rs.MoveNext
        iData_LV = iData_LV + 1
Loop
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Sub SudahTerimaRLain()
On Error GoTo ERRFix
iData_LV = 0
Set rs = Nothing
strSQL = "SELECT DISTINCT TOP " & txtJmlData.Text & " NoPendaftaran, NoCM, NamaPasien, JK, RuanganPelayanan, TglMasuk, TglPulang, TglKirim, TglTerima, RuanganPengirim, KeteranganKirim, UserPengirim, RuanganTujuan, KeteranganTerima, UserPenerima, KdRuanganPelayanan, KdRuanganTujuan FROM V_DokumenRekamMedisPasien " & _
            "WHERE (NamaPasien LIKE '%" & txtParameter.Text & "%' OR NoCM LIKE '%" & txtParameter.Text & "%' OR RuanganPelayanan LIKE '%" & txtParameter.Text & "%') " & _
            "AND (TglKirim IS NOT NULL) " & _
            "AND (TglTerima IS NOT NULL) " & _
            "AND (KdRuanganPengirim = '" & mstrKdRuangan & "') " & stFilter & mstrFilter
Call msubRecFO(rs, strSQL)
lsvDokumen.ListItems.Clear
Do While Not rs.EOF
    Set LI_LV = lsvDokumen.ListItems.Add(, , IIf(IsNull(rs("NoPendaftaran")) = True, "", rs("NoPendaftaran")))
        LI_LV.SubItems(1) = rs("NoCM")
        LI_LV.SubItems(2) = rs("NamaPasien")
        LI_LV.SubItems(3) = rs("JK")
        LI_LV.SubItems(4) = rs("RuanganPelayanan")
        LI_LV.SubItems(5) = rs("TglMasuk")
        LI_LV.SubItems(6) = IIf(IsNull(rs("TglPulang")) = True, "", rs("TglPulang"))
        LI_LV.SubItems(7) = IIf(IsNull(rs("TglKirim")) = True, "", rs("TglKirim"))
        LI_LV.SubItems(8) = IIf(IsNull(rs("TglTerima")) = True, "", rs("TglTerima"))
        LI_LV.SubItems(9) = IIf(IsNull(rs("RuanganPengirim")) = True, "", rs("RuanganPengirim"))
        LI_LV.SubItems(10) = IIf(IsNull(rs("UserPengirim")) = True, "", rs("UserPengirim"))
        LI_LV.SubItems(11) = IIf(IsNull(rs("RuanganTujuan")) = True, "", rs("RuanganTujuan"))
        LI_LV.SubItems(12) = IIf(IsNull(rs("UserPenerima")) = True, "", rs("UserPenerima"))
        LI_LV.SubItems(13) = IIf(IsNull(rs("KdRuanganPelayanan")) = True, "", rs("KdRuanganPelayanan").Value)
        LI_LV.SubItems(14) = IIf(IsNull(rs("KdRuanganTujuan")) = True, "", rs("KdRuanganTujuan").Value)
        rs.MoveNext
        iData_LV = iData_LV + 1
Loop
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Private Sub chkPilihSemua_Click()
On Error GoTo ERRFix
Call PilihSemua
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Public Sub cmdCari_Click()
On Error GoTo ERRFix
MousePointer = vbHourglass
If Trim(txtJmlData.Text) = "" Then txtJmlData.Text = 50
If optTglMasuk.Value = True Then
    mstrFilter = " AND TglMasuk BETWEEN '" & Format(dtpAwal.Value, "yyyy-MM-dd HH:mm:00") & "'AND '" & Format(dtpAkhir.Value, "yyyy-MM-dd HH:mm:59") & "'"
ElseIf optTglPulang.Value = True Then
    mstrFilter = " AND TglPulang BETWEEN '" & Format(dtpAwal.Value, "yyyy-MM-dd HH:mm:00") & "'AND '" & Format(dtpAkhir.Value, "yyyy-MM-dd HH:mm:59") & "'"
ElseIf optTglKirim.Value = True Then
    mstrFilter = " AND TglKirim BETWEEN '" & Format(dtpAwal.Value, "yyyy-MM-dd HH:mm:00") & "'AND '" & Format(dtpAkhir.Value, "yyyy-MM-dd HH:mm:59") & "'"
ElseIf optTglTerima.Value = True Then
    mstrFilter = " AND TglTerima BETWEEN '" & Format(dtpAwal.Value, "yyyy-MM-dd HH:mm:00") & "'AND '" & Format(dtpAkhir.Value, "yyyy-MM-dd HH:mm:59") & "'"
End If
mstrFilter = mstrFilter & " ORDER BY NoPendaftaran, TglMasuk"
With lsvDokumen
    lsvDokumen.ColumnHeaders(14).Width = 0 'KDRP
    lsvDokumen.ColumnHeaders(15).Width = 0 'KDRT
    lsvDokumen.ColumnHeaders(1).Width = 300 'NP
    lsvDokumen.ColumnHeaders(2).Width = 1200 'RM
    lsvDokumen.ColumnHeaders(3).Width = 3000 'Nama
    lsvDokumen.ColumnHeaders(4).Width = 500 'JK
    lsvDokumen.ColumnHeaders(5).Width = 2000 'RP
    lsvDokumen.ColumnHeaders(6).Width = 2000 'Masuk
    lsvDokumen.ColumnHeaders(7).Width = 0 'Pulang
    lsvDokumen.ColumnHeaders(8).Width = 2000 'Kirim
    lsvDokumen.ColumnHeaders(9).Width = 2000 'Terima
    lsvDokumen.ColumnHeaders(10).Width = 2000 'RK
End With
If optBlmKirimRlain.Value = True Then
    Call BelumKirimRLain
    cmdKirim.Enabled = False
    cmdTerima.Enabled = False
ElseIf optSdhKirimRLainBlmTerima.Value = True Then
    Call SudahKirimRLainBelumTerima
    cmdKirim.Enabled = False
    cmdTerima.Enabled = True
ElseIf optBlmKirimR.Value = True Then
    Call BelumKirimR
    cmdKirim.Enabled = True
    cmdTerima.Enabled = False
ElseIf optSdhKirimBlmTerimaRLain.Value = True Then
    Call SudahKirimBelumTerimaRLain
    cmdKirim.Enabled = False
    cmdTerima.Enabled = False
ElseIf optSdhTerimaRLain.Value = True Then
    Call SudahTerimaRLain
    cmdKirim.Enabled = False
    cmdTerima.Enabled = False
End If
MousePointer = vbDefault
Exit Sub
ERRFix:
    MousePointer = vbDefault
End Sub

Private Sub cmdKirim_Click()
dcRuanganTujuan.Text = ""
fraRuangan.Visible = True
fraDaftar.Enabled = False
cmdKirim.Enabled = False
End Sub

Private Sub sp_KirimDokumenRekamMedis(ByVal adoCommand As ADODB.Command)
    Set dbcmd = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, iData_NP)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, iData_NRM)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan) 'ruangan pengirim
        .Parameters.Append .CreateParameter("KdRuanganTujuan", adChar, adParamInput, 3, iData_KDRTujuan) 'ruangan penerima
        .Parameters.Append .CreateParameter("TglKirim", adDate, adParamInput, , Format(Now, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("TglTerima", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("IdUserKirim", adChar, adParamInput, 10, strIDPegawai)
        .Parameters.Append .CreateParameter("IdUserTerima", adChar, adParamInput, 10, strIDPegawai)
        .Parameters.Append .CreateParameter("KeteranganKirim", adVarChar, adParamInput, 200, Null)
        .Parameters.Append .CreateParameter("KeteranganTerima", adVarChar, adParamInput, 200, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.AU_KirimTerimaDokumenRM"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan dokumen rekam medis Pasien", vbCritical, "Validasi"
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Private Sub cmdTerima_Click()
On Error GoTo ERRFix
Dim i As Integer
If iData_LV <> 0 Then
    For i = 1 To lsvDokumen.ListItems.Count
        If lsvDokumen.ListItems(i).Checked = True Then
            If lsvDokumen.ListItems(i).SubItems(8) = "" Then
                iData_NP = lsvDokumen.ListItems(i).Text
                iData_NRM = lsvDokumen.ListItems(i).SubItems(1)
                iData_KDRTujuan = lsvDokumen.ListItems(i).SubItems(14)
                Call sp_TerimaDokumenRekamMedis(dbcmd)
            End If
        End If
    Next
End If
Call cmdCari_Click
Exit Sub
ERRFix:
    Call msubPesanError
End Sub

Private Sub sp_TerimaDokumenRekamMedis(ByVal adoCommand As ADODB.Command)
    Set dbcmd = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, iData_NP)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, iData_NRM)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdRuanganTujuan", adChar, adParamInput, 3, iData_KDRTujuan)
        .Parameters.Append .CreateParameter("TglKirim", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("TglTerima", adDate, adParamInput, , Format(Now, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("IdUserKirim", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("IdUserTerima", adChar, adParamInput, 10, strIDPegawai)
        .Parameters.Append .CreateParameter("KeteranganKirim", adVarChar, adParamInput, 200, Null)
        .Parameters.Append .CreateParameter("KeteranganTerima", adVarChar, adParamInput, 200, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.AU_KirimTerimaDokumenRM"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan dokumen rekam medis Pasien", vbCritical, "Validasi"
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dtpAkhir_Change()
    'dtpAkhir.MaxDate = Now
End Sub

Private Sub dtpAkhir_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdCari.SetFocus
End Sub

Private Sub dtpAwal_Change()
    dtpAwal.MaxDate = Now
End Sub

Private Sub dtpAwal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dtpAkhir.SetFocus
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Then
        Call cmdCari_Click
'        frmCetakDaftarDokumenRekamMedisPasien.Show
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub Form_Load()
Call centerForm(Me, MDIUtama)
dtpAkhir.Value = Format(Now, "dd MMM yyyy 23:59:59")
dtpAwal.Value = Format(DateAdd("M", -1, dtpAkhir.Value), "dd MMM yyyy 00:00:00")
dtpTglKirim = Now
dtpTglTerima = Now
Call DC
Call cmdCari_Click
mblnForm = True
txtJmlData.Text = 100
End Sub

Private Sub Form_Unload(Cancel As Integer)
    mblnForm = False
End Sub

Private Sub optBlmKirimR_Click()
Call cmdCari_Click
End Sub

Private Sub optBlmKirimRlain_Click()
Call cmdCari_Click
End Sub

Private Sub optSdhKirimBlmTerimaRLain_Click()
Call cmdCari_Click
End Sub

Private Sub optSdhKirimRLainBlmTerima_Click()
Call cmdCari_Click
End Sub

Private Sub optSdhTerimaRLain_Click()
Call cmdCari_Click
End Sub

Private Sub txtJmlData_KeyPress(KeyAscii As Integer)
Call SetKeyPressToNumber(KeyAscii)
End Sub

Private Sub txtJmlData_LostFocus()
If Trim(txtJmlData.Text) = "" Then txtJmlData.Text = 50
End Sub

Private Sub txtParameter_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Call cmdCari_Click
End Sub
