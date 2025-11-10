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
   ClientWidth     =   18225
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   18225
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
      Width           =   18165
      Begin VB.CommandButton cmdExport 
         Caption         =   "&Export"
         Height          =   495
         Left            =   12960
         TabIndex        =   20
         Top             =   360
         Width           =   1665
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Penindak"
         Height          =   495
         Left            =   14760
         TabIndex        =   18
         Top             =   360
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
         Left            =   12960
         TabIndex        =   5
         Top             =   360
         Width           =   1665
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   16320
         TabIndex        =   6
         Top             =   360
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
      Width           =   18195
      Begin VB.Frame Frame4 
         Caption         =   "Penindak"
         Height          =   3135
         Left            =   5760
         TabIndex        =   16
         Top             =   1920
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
         Left            =   6720
         TabIndex        =   13
         Top             =   480
         Width           =   1815
      End
      Begin VB.OptionButton optselesai 
         Caption         =   "Selesai Operasi"
         Height          =   255
         Left            =   8880
         TabIndex        =   12
         Top             =   480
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
         Left            =   12240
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
            Format          =   156565507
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
            Format          =   156565507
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
         Width           =   17895
         _ExtentX        =   31565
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
      Left            =   16320
      Picture         =   "FrmLaporanJadwalOperasi.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "FrmLaporanJadwalOperasi.frx":0D88
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "FrmLaporanJadwalOperasi.frx":3749
      Stretch         =   -1  'True
      Top             =   0
      Width           =   16335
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

Private Sub cmdExport_Click()
   On Error GoTo ErrExport
    Dim excelApp As Excel.Application
    Dim excelWB As Excel.Workbook
    Dim excelWS As Excel.Worksheet
    Dim rowCounter As Integer
    Dim rsExport As New ADODB.recordset
    Dim Sheet As Worksheet
    
    Dim strExport As String
    
'    Dim bln As Integer
'    bln = Month(dtpAwal.Value)
    
    Dim bulan As String
    bulan = UCase(MonthName(Month(DTPickerAwal.Value)))
    
    MousePointer = vbHourglass
    
    Set excelApp = CreateObject("Excel.Application")
    
    'excelApp.Visible = True
    excelApp.DisplayAlerts = False
    
    Set excelWB = excelApp.Workbooks.Add
    
'    For Each Sheet In excelWB.Sheets
'        If Not Sheet.Name = "OPERASI" Then
'            Sheet.Delete
'        End If
'    Next Sheet
    
    Set excelWS = excelWB.Worksheets(1)
    
'        excelWS.Cells(1, 1) = strNNamaRS
'        excelWS.Cells(2, 1) = strNAlamatRS & ", " & strNKotaRS & " " & "Kode Pos " & " " & strNKodepos & " " & "Telp." & " " & strNTeleponRS
'        excelWS.Cells(3, 1) = strWebsite & ", " & strEmail

    If optrencana.Value = True Then
        excelWS.Range("A1:M1").Merge
        excelWS.Range("A2:M2").Merge
        excelWS.Range("A3:M3").Merge
        excelWS.Range("A4:M4").Merge
        excelWS.Range("A5:M5").Merge
    Else
        excelWS.Range("A1:Q1").Merge
        excelWS.Range("A2:Q2").Merge
        excelWS.Range("A3:Q3").Merge
        excelWS.Range("A4:Q4").Merge
        excelWS.Range("A5:Q5").Merge
        
    End If
    
    excelWS.Range("A1:Q1").horizontalAlignment = xlCenter
    excelWS.Range("A1:Q1").Font.Size = 12
    excelWS.Range("A1:Q1").Font.Bold = True
    excelWS.Cells(1, 1).Value = strNNamaRS
    
'    excelWS.Columns(5).NumberFormat = "@"
'    excelWS.Columns(12).NumberFormat = "@"
'    excelWS.Columns(17).NumberFormat = "@"
'    excelWS.Columns(20).NumberFormat = "@"
'    excelWS.Cells(2, 1).value = "RSUD MALINAU"
    
    excelWS.Range("A2:Q2").horizontalAlignment = xlCenter
    excelWS.Range("A2:Q2").Font.Size = 12
    excelWS.Range("A2:Q2").Font.Bold = True
    excelWS.Cells(2, 1).Value = strNAlamatRS & ", " & strNKotaRS & " Kode Pos " & strNKodepos & " Telp. " & strNTeleponRS & "- "
    excelWS.Cells(3, 1).Value = strWebsite & ", " & strEmail
    excelWS.Cells(4, 1).Value = "Periode :   " & Format(DTPickerAwal.Value, "dd - MM - yyyy") & " s/d " & Format(DTPickerAwal.Value, "dd - MM - yyyy")
    If optrencana.Value = True Then
        excelWS.Cells(1, 1).Value = "DAFTAR RENCANA OPERASI"
    Else
        excelWS.Cells(1, 1).Value = "DAFTAR SELESAI OPERASI"
    End If

    excelWS.Range("A3:Q3").horizontalAlignment = xlCenter
    excelWS.Range("A3:Q3").Font.Size = 12
    excelWS.Range("A3:Q3").Font.Bold = True
    
    excelWS.Range("A4:Q4").horizontalAlignment = xlCenter
    excelWS.Range("A4:Q4").Font.Size = 12
    excelWS.Range("A4:Q4").Font.Bold = True
    
    excelWS.Range("A5:Q5").horizontalAlignment = xlCenter
    excelWS.Range("A5:Q5").Font.Size = 12
    excelWS.Range("A5:Q5").Font.Bold = True
    excelWS.Range("M:N").columnWidth = 50
    excelWS.Range("M:N").WrapText = True
    
    strExport = strSQL
    Call msubRecFO(rsExport, strExport)
    Call subRStoExcel(rsExport, excelWS, 7, 1, True, 14994616)
    'excelWS.Range("A3:K3").Interior.color = 14994616
    
    excelWS.Name = "OPERASI"
    'munculin ke user belakangan..klo duluan muncul ntar prosesnya lebih lama
    excelApp.Visible = True
    'memberikan control objek excel ke user..klo excel di close..di memory ikut ke close
    excelApp.UserControl = True
    
    Set rsExport = Nothing
    Set excelWS = Nothing
    Set excelWB = Nothing
    Set excelApp = Nothing
    
    MousePointer = vbNormal
    Exit Sub
ErrExport:
    msubPesanError Err.Description
    MousePointer = vbNormal
    
End Sub

Sub subRStoExcel(paramRS As ADODB.recordset, paramSheet As Excel.Worksheet, lngStartRow As Long, lngStartCol As Long, Optional blnWithHeader As Boolean = False, Optional lngHeaderColor As Long = 16777215)

    Dim rowCount As Long
    Dim colCount As Long
    Dim r As Long
    Dim C As Long
    Dim cHead As Integer
    r = 1
    C = 1
    cHead = 1
    rowCount = paramRS.RecordCount + IIf(blnWithHeader = True, 1, 0)
    colCount = paramRS.Fields.Count
    With paramSheet
        If blnWithHeader = True Then
            For cHead = 1 To colCount
                .Cells(r + lngStartRow - 1, cHead + lngStartCol - 1).Value = paramRS.Fields(cHead - 1).Name
                .Cells(r + lngStartRow - 1, cHead + lngStartCol - 1).BorderAround , xlThin
                .Cells(r + lngStartRow - 1, cHead + lngStartCol - 1).Interior.color = lngHeaderColor
            Next cHead
            r = r + 1
        End If
        
        For r = r To rowCount
            For C = 1 To colCount
'                .Cells(r + lngStartRow - 1, C + lngStartCol - 1).NumberFormat = "@"
                .Cells(r + lngStartRow - 1, C + lngStartCol - 1).BorderAround , xlThin
                If (paramRS.Fields(C - 1).Value) = True Then
                    .Cells(r + lngStartRow - 1, C + lngStartCol - 1).Value = paramRS.Fields(C - 1)
                Else
                    .Cells(r + lngStartRow - 1, C + lngStartCol - 1).Value = paramRS.Fields(C - 1).Value
                End If
                
            Next C
            paramRS.MoveNext

        Next r
    End With
    paramSheet.Columns("A:Q").EntireColumn.AutoFit
    paramSheet.Columns("A:Q").EntireRow.AutoFit
    'contoh Untuk hide Columns
'    If optTanggal.Value = True Then
'        paramSheet.Columns("C:E").EntireColumn.Hidden = True
'        paramSheet.Columns("G:H").EntireColumn.Hidden = True
'    Else
'        paramSheet.Columns("C:D").EntireColumn.Hidden = True
'        paramSheet.Columns("F:G").EntireColumn.Hidden = True
'    End If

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
'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    'Frame3.Visible = False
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
   
    If DTPickerAwal.Value > DTPickerAkhir.Value Then
    MsgBox "Masukan tanggal dengan benar!", vbExclamation
    DTPickerAwal.Value = Format(Now, "dd MMM yyyy 00:00:00")
    DTPickerAkhir.Value = Format(Now, "dd MMM yyyy 23:59:59")
    End If
    
    If optrencana.Value = True Then
    strSQL = "Select distinct namapasien,nocm,jk,Tahun,Bulan,Hari,namaruangan,tglrencanaoperasi,Diagnosa,dbo.FB_TakeNamaPelayanan(nopendaftaran,NoIBS) as NamaPelayanan,NamaDokterPerujuk,Namapenjamin,JenisOperasi from V_JadwalOperasiNew where tglselesaioperasi is null and (namapasien like '%" & txtParameter.Text & "%' or nocm like '%" & txtParameter.Text & "%') and tglRencanaOperasi between '" & Format(DTPickerAwal.Value, "yyyy/MM/dd HH:mm:ss") & "' and '" & Format(DTPickerAkhir.Value, "yyyy/MM/dd HH:mm:ss") & "' and (StatusOperasi <> 'Y') AND (TglRencanaOperasi IS NOT NULL)"
    Else
    strSQL = "Select distinct namapasien,nocm,jk,Tahun,Bulan,Hari,namaruangan,tglrencanaoperasi,TglMulaiAnastesi,TglSelesaiAnastesi,TglMulaiOperasi,TglSelesaiOperasi,Diagnosa,dbo.FB_TakeNamaPelayanan(nopendaftaran,NoIBS) as NamaPelayanan,NamaDokterPerujuk,Namapenjamin,JenisOperasi from V_JadwalOperasiNew where tglselesaioperasi is not null and tglselesaioperasi between '" & Format(DTPickerAwal.Value, "yyyy/MM/dd HH:mm:ss") & "' and '" & Format(DTPickerAkhir.Value, "yyyy/MM/dd HH:mm:ss") & "' and (namapasien like '%" & txtParameter.Text & "%' or nocm like '%" & txtParameter.Text & "%') and (StatusOperasi = 'Y') AND (TglRencanaOperasi IS NOT NULL)"
    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dgData.DataSource = rs
    If optrencana.Value = True Then Call subSetGridRencana Else Call subSetGridSelesai
    Exit Sub
errLoad:
    msubPesanError
'    Resume 0
End Sub

Private Sub subSetGrid()

    With dgData
    
        .Columns(0).Caption = "Nama Pasien"
        .Columns(0).Width = 2200
        .Columns(1).Caption = "NO.RM"
        .Columns(1).Width = 1500
        .Columns(2).Caption = "JK"
        .Columns(2).Width = 300
        .Columns(3).Caption = "Tahun"
        .Columns(3).Width = 300
        .Columns(4).Caption = "Bulan"
        .Columns(4).Width = 300
        .Columns(5).Caption = "Hari"
        .Columns(5).Width = 300
        .Columns(6).Caption = "Ruangan Perujuk"
        .Columns(6).Width = 1500
        .Columns(7).Caption = "TGL.Rencana Operasi"
        .Columns(7).Width = 1500
        .Columns(8).Caption = "Diagnosa"
        .Columns(8).Width = 2000
        .Columns(9).Caption = "Nama Pelayanan"
        .Columns(9).Width = 1500
        .Columns(10).Caption = "Dokter Perujuk"
        .Columns(11).Width = 1500
        .Columns(11).Caption = "Penjamin"
        .Columns(11).Width = 1000
        
        
        
'        .Columns(0).Caption = "NO.RM"
'        .Columns(0).Width = 1500
'        .Columns(1).Caption = "Nama Pasien"
'        .Columns(1).Width = 2200
'        .Columns(2).Caption = "JK"
'        .Columns(2).Width = 300
'        .Columns(3).Caption = "Ruangan Perujuk"
'        .Columns(3).Width = 1500
'        .Columns(4).Caption = "Nopendaftaran"
'        .Columns(4).Width = 1500
'
'        .Columns(5).Caption = "No.IBS"
'        .Columns(5).Width = 1500
'
'        .Columns(6).Caption = "TGL.Rencana Operasi"
'        .Columns(6).Width = 1500
'        .Columns(7).Caption = "TGL.Mulai Anastesi"
'        .Columns(7).Width = 1800
'        .Columns(8).Caption = "TGL.Selesai Anastesi"
'        .Columns(8).Width = 1500
'        .Columns(9).Caption = "TGL.Mulai Operasi"
'        .Columns(9).Width = 1500
'        .Columns(10).Caption = "TGL.Selesai Operasi"
'        .Columns(10).Width = 1500
'        .Columns(11).Caption = "Jenis Operasi"
'        .Columns(11).Width = 1500
'        .Columns(12).Caption = "No riwayat"
'        .Columns(12).Width = 1500

    End With
End Sub

Private Sub subSetGridSelesai()

    With dgData
    
        .Columns(0).Caption = "Nama Pasien"
        .Columns(0).Width = 2500
        .Columns(1).Caption = "NO.RM"
        .Columns(1).Width = 900
        .Columns(2).Caption = "JK"
        .Columns(2).Width = 500
        .Columns(3).Caption = "Tahun"
        .Columns(3).Width = 500
        .Columns(4).Caption = "Bulan"
        .Columns(4).Width = 500
        .Columns(5).Caption = "Hari"
        .Columns(5).Width = 500
        .Columns(6).Caption = "Ruangan Perujuk"
        .Columns(6).Width = 1500
        .Columns(7).Caption = "TGL.Rencana Operasi"
        .Columns(7).Width = 2000
        .Columns(8).Caption = "TGL.Mulai Anastesi"
        .Columns(8).Width = 2000
        .Columns(9).Caption = "TGL.Selesai Anastesi"
        .Columns(9).Width = 2000
        .Columns(10).Caption = "TGL.Mulai Operasi"
        .Columns(10).Width = 2000
        .Columns(11).Caption = "TGL.Selesai Operasi"
        .Columns(11).Width = 2000
        .Columns(12).Caption = "Diagnosa"
        .Columns(12).Width = 2000
        .Columns(13).Caption = "Nama Pelayanan"
        .Columns(13).Width = 3000
        .Columns(14).Caption = "Dokter Perujuk"
        .Columns(14).Width = 2000
        .Columns(15).Caption = "Penjamin"
        .Columns(15).Width = 1000
        .Columns(16).Caption = "Jenis Operasi"
        .Columns(16).Width = 1500
    End With
End Sub

Private Sub subSetGridRencana()

    With dgData
    
        .Columns(0).Caption = "Nama Pasien"
        .Columns(0).Width = 2500
        .Columns(1).Caption = "NO.RM"
        .Columns(1).Width = 900
        .Columns(2).Caption = "JK"
        .Columns(2).Width = 300
        .Columns(3).Caption = "Tahun"
        .Columns(3).Width = 500
        .Columns(4).Caption = "Bulan"
        .Columns(4).Width = 500
        .Columns(5).Caption = "Hari"
        .Columns(5).Width = 500
        .Columns(6).Caption = "Ruangan Perujuk"
        .Columns(6).Width = 1800
        .Columns(7).Caption = "TGL.Rencana Operasi"
        .Columns(7).Width = 2000
        .Columns(8).Caption = "Diagnosa"
        .Columns(8).Width = 2000
        .Columns(9).Caption = "Nama Pelayanan"
        .Columns(9).Width = 3000
        .Columns(10).Caption = "Dokter Perujuk"
        .Columns(10).Width = 2000
        .Columns(11).Caption = "Penjamin"
        .Columns(11).Width = 1000
        .Columns(12).Caption = "Jenis Operasi"
        .Columns(12).Width = 1500
    End With
End Sub

Private Sub optrencana_Click()
cmdCari_Click
'Frame3.Visible = False
Frame3.Caption = "Periode Tanggal Rencana Operasi"
End Sub

Private Sub optselesai_Click()
cmdCari_Click
'Frame3.Visible = True
Frame3.Caption = "Periode Tanggal Selesai Operasi"
End Sub

Private Sub txtParameter_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then Call cmdCari_Click
End Sub

