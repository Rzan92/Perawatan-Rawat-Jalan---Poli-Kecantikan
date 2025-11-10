VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmDaftarAntrianOderResepPasien 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Daftar Antrian Pasien"
   ClientHeight    =   9075
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   17115
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDaftarAntrianOderResepPasien.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   17115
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
      Height          =   8055
      Left            =   0
      TabIndex        =   4
      Top             =   960
      Width           =   17055
      Begin VB.TextBox txtParameter 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   120
         TabIndex        =   13
         Top             =   495
         Width           =   2895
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
         Left            =   11160
         TabIndex        =   5
         Top             =   150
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
            Format          =   167575555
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
            Format          =   167575555
            UpDown          =   -1  'True
            CurrentDate     =   38212
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "s/d"
            Height          =   210
            Left            =   3120
            TabIndex        =   6
            Top             =   315
            Width           =   255
         End
      End
      Begin MSDataGridLib.DataGrid dgDaftarAntrianPasien 
         Height          =   2655
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   16815
         _ExtentX        =   29660
         _ExtentY        =   4683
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
      Begin MSDataListLib.DataCombo dcStatusPeriksa 
         Height          =   360
         Left            =   6360
         TabIndex        =   9
         Top             =   480
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   "DataCombo1"
      End
      Begin MSDataListLib.DataCombo dcDokterPemeriksa 
         Height          =   360
         Left            =   3120
         TabIndex        =   10
         Top             =   480
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid dgDetailbarangEResep 
         Height          =   4215
         Left            =   120
         TabIndex        =   12
         Top             =   3720
         Width           =   16815
         _ExtentX        =   29660
         _ExtentY        =   7435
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Masukkan Nama Pasien /  No. RM"
         Height          =   240
         Index           =   0
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   2880
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Dokter Pemeriksa"
         Height          =   240
         Index           =   2
         Left            =   3120
         TabIndex        =   11
         Top             =   240
         Width           =   1500
      End
      Begin VB.Label lblJumData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data 0/0"
         ForeColor       =   &H00FF0000&
         Height          =   210
         Left            =   9600
         TabIndex        =   8
         Top             =   480
         Width           =   1440
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Status Periksa"
         Height          =   240
         Index           =   1
         Left            =   6360
         TabIndex        =   7
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   15240
      Picture         =   "frmDaftarAntrianOderResepPasien.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmDaftarAntrianOderResepPasien.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmDaftarAntrianOderResepPasien.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   15375
   End
End
Attribute VB_Name = "frmDaftarAntrianOderResepPasien"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub cmdCari_Click()
    On Error GoTo errLoad
    Dim STSPeriksa As String
    STSPeriksa = "And idDokterOrder like '%" & dcDokterPemeriksa.BoundText & "%'"
    strSQL = "select DISTINCT NoOrder,cast(TglOrder as Date) as TglOrder,NoPendaftaran,NoCM,NamaLengkap as NamaPasien,NamaRuangan,JenisPasien,NamaDokter " & _
             " from V_StrukOrderEResepOAPasien " & _
             " where (NamaLengkap like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') " & STSPeriksa & " and NamaRuangan='" & strNNamaRuangan & "' and tglOrder between '" & Format(dtpAwal.Value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.Value, "yyyy/MM/dd HH:mm:59") & "' ORDER BY TglOrder"
    Set rs = Nothing
    Call msubRecFO(rs, strSQL)
    Set dgDaftarAntrianPasien.DataSource = rs
    Call SetGridAntrianPasien
    lblJumData.Caption = "Data 0/" & rs.RecordCount
    Exit Sub
errLoad:
    msubPesanError
    Set rs = Nothing
End Sub

Private Sub cmdCari_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dgDaftarAntrianPasien.SetFocus
End Sub

'Private Sub cmdTP_Click()
'If dgDaftarAntrianPasien.ApproxCount = 0 Then Exit Sub
'    With frmOrderEresepOA
'        .Show
'        .txtNoOrder.Text = dgDaftarAntrianPasien.Columns("NoOrder").Value
'        .txtNoPendaftaranOA.Text = dgDaftarAntrianPasien.Columns("NoPendaftaran").Value
'        .txtNoCMOA.Text = dgDaftarAntrianPasien.Columns("NoCM").Value
'        .txtNamaPasien.Text = dgDaftarAntrianPasien.Columns("Nama Pasien").Value
'        .txtPenjamin.Text = dgDaftarAntrianPasien.Columns("JenisPasien").Value
'        .txtRP.Text = mstrNamaRuangan
'        .dtpTglMasuk.Value = dgDaftarAntrianPasien.Columns("Tglmasuk").Value
'        .txtDokter.Text = dgDaftarAntrianPasien.Columns("NamaDokter").Value
'        If dgDaftarAntrianPasien.Columns("JenisKelamin").Value = "L" Then
'            .txtSex.Text = "Laki-Laki"
'        Else
'            .txtSex.Text = "Perempuan"
'        End If
'        .txtThn.Text = dgDaftarAntrianPasien.Columns("UmurTahun").Value
'        .txtBln.Text = dgDaftarAntrianPasien.Columns("UmurBulan").Value
'        .txtHr.Text = dgDaftarAntrianPasien.Columns("UmurHari").Value
'        .DataBarang
'        .dcJenisObat.SetFocus
'    End With
'End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dgDaftarAntrianPasien_Click()
'    WheelHook.WheelUnHook
'    Set MyProperty = dgDaftarAntrianPasien
'    WheelHook.WheelHook dgDaftarAntrianPasien
'
    strSQL = "select TglResep, NamaBarang,  JumlahBarang, AturanPakai, ' ', NamaBarangDepo, JumlahBarangDepo, SatuanEtiket " & _
             " from V_DetailOrderEResepOAPasien " & _
             " where NoOrder ='" & dgDaftarAntrianPasien.Columns("NoOrder").Value & "' And (NamaLengkap like '%" & txtParameter.Text & "%' OR NoCM like '%" & txtParameter.Text & "%') and NamaRuangan='" & strNNamaRuangan & "' and tglOrder between '" & Format(dtpAwal.Value, "yyyy/MM/dd HH:mm:00") & "' and '" & Format(dtpAkhir.Value, "yyyy/MM/dd HH:mm:59") & "' ORDER BY TglOrder"
    Set rs = Nothing
    Call msubRecFO(rs, strSQL)
    Set dgDetailbarangEResep.DataSource = rs
    Call SetGridDetailBarangEresep
    
End Sub

Private Sub dgDaftarAntrianPasien_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then cmdPasienDirujuk.SetFocus
End Sub

Private Sub dgDaftarAntrianPasien_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error Resume Next
    lblJumData.Caption = "Data " & dgDaftarAntrianPasien.Bookmark & "/" & dgDaftarAntrianPasien.ApproxCount
End Sub

Private Sub dtpAkhir_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdCari.SetFocus
End Sub

Private Sub dtpAwal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dtpAkhir.SetFocus
End Sub

Private Sub Form_Activate()
    Call cmdCari_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub Form_Load()
    On Error GoTo errLoad

    mblnFormDaftarAntrian = True
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)
    dtpAwal.Value = Format(Now, "dd MMM yyyy 00:00:00")
    dtpAkhir.Value = Format(Now, "dd MMM yyyy 23:59:59")
    dcStatusPeriksa.BoundText = ""

    Call subLoadDcSource
    Call cmdCari_Click

    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub subLoadDcSource()
    On Error GoTo errLoad
    Call msubDcSource(dcDokterPemeriksa, rs, "SELECT KodeDokter AS [Kode Dokter],NamaDokter AS [Nama Dokter] FROM V_DaftarDokter")
    
'    strSQL = "Select * From StatusPeriksaPasien where statusEnabled='1'"
'    Call msubDcSource(dcStatusPeriksa, rs, strSQL)
'    If rs.EOF = False Then dcStatusPeriksa.BoundText = rs(0).Value
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Sub SetGridAntrianPasien()
    On Error Resume Next
    With dgDaftarAntrianPasien
        .Columns(0).Width = 1100
        .Columns(0).Alignment = dbgCenter
        .Columns(1).Width = 1050
        .Columns(1).Caption = "Tgl. Order"
        .Columns(2).Width = 1500
        .Columns(2).Caption = "No. Pendaftaran"
        .Columns(2).Alignment = dbgCenter
        .Columns(3).Width = 950
        .Columns(3).Caption = "No. CM"
        .Columns(3).Alignment = dbgCenter
        .Columns(4).Width = 4500
        .Columns(4).Caption = "Nama Pasien"
        .Columns(5).Width = 1500
        .Columns(5).Caption = "Nama Ruangan"
        .Columns(6).Width = 1150
        .Columns(6).Caption = "Jenis Pasien"
        .Columns(7).Width = 4500
        .Columns(7).Caption = "Nama Dokter"
    End With
End Sub

Sub SetGridDetailBarangEresep()
    On Error Resume Next
    With dgDetailbarangEResep
        .Columns(0).Width = 1800
        .Columns(0).Alignment = dbgCenter
        .Columns(1).Width = 3000
        .Columns(1).Caption = "Nama Barang (Eresep)"
        .Columns(2).Width = 1500
        .Columns(2).Caption = "Jumlah Barang (Eresep)"
        .Columns(2).Alignment = dbgCenter
        .Columns(3).Width = 2500
        .Columns(3).Caption = "Aturan Pakai (Eresep)"
        .Columns(4).Width = 50  'Pembatas Antara Antrian Dokter Dan Depo
        .Columns(5).Width = 3000
        .Columns(5).Caption = "Nama Barang (Depo)"
        .Columns(6).Width = 1500
        .Columns(6).Caption = "Jumlah Barang (Depo)"
        .Columns(6).Alignment = dbgCenter
        .Columns(7).Width = 2500
        .Columns(7).Caption = "Aturan Pakai (Depo)"
        End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    mblnFormDaftarAntrian = False
End Sub

Private Sub txtParameter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then
        Call cmdCari_Click
        txtParameter.SetFocus
    End If
End Sub

