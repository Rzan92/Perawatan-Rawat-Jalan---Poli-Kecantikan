VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmRekapHarianIndikator 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Rekap Harian Indikator"
   ClientHeight    =   8475
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   17910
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
   ScaleHeight     =   8475
   ScaleWidth      =   17910
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   6840
      TabIndex        =   6
      Top             =   1080
      Width           =   3135
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   615
         Left            =   1680
         TabIndex        =   8
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCetak 
         Caption         =   "&Cetak"
         Height          =   615
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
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
      TabIndex        =   1
      Top             =   1080
      Width           =   6735
      Begin VB.Frame Frame4 
         Caption         =   "Klinik"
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
         Width           =   2895
         Begin VB.ComboBox CbKlinik 
            Height          =   330
            Left            =   120
            TabIndex        =   9
            Top             =   240
            Width           =   2655
         End
      End
      Begin VB.CommandButton CmdLihat 
         Caption         =   "&Lihat"
         Height          =   615
         Left            =   5640
         TabIndex        =   4
         Top             =   240
         Width           =   975
      End
      Begin VB.Frame Frame3 
         Caption         =   "Bulan"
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
         Left            =   3120
         TabIndex        =   2
         Top             =   120
         Width           =   2415
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   375
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "MMM yyyy"
            Format          =   117243907
            UpDown          =   -1  'True
            CurrentDate     =   38212
         End
      End
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   2160
      Width           =   18615
      _ExtentX        =   32835
      _ExtentY        =   11033
      _Version        =   393216
      AllowUserResizing=   1
      Appearance      =   0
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
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Stretch         =   -1  'True
      Top             =   0
      Width           =   16815
   End
End
Attribute VB_Name = "frmRekapHarianIndikator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public i As Integer
Public x As Integer
Public Y As Integer
Public Patok As Integer
Public NHari As String
Public Pointer As Integer
Public NBaru As Integer
Public NLama As Integer
Public Jml As Integer
Public tgl As String

Private Sub cmdCetak_Click()
Dim getapp As Excel.Application
Dim getwbk As Excel.Workbook
Dim getwsh As Excel.Worksheet
Dim Baris As Long


    'Set Untuk Applicasi Office ,Workbooks dan WorkSheets
    Set getapp = New Excel.Application
    Set getwbk = getapp.Workbooks.Add
    Set getwsh = getwbk.Worksheets.Add
    
    With getwsh
        
        'label judul
        .Cells(1, 1) = "REKAP HARIAN INDIKATOR UMUM DAN MUTU"
        
        'label klinik dan tanggal
        .Cells(3, 1) = "Klinik  :" & CbKlinik
        .Cells(4, 1) = "BULAN   :" & Format(DTPicker1, "MMM yyyy")
                
        'isi kolom
        With Grid
        Baris = 6
            For x = 0 To .Rows - 1
                For Y = 1 To .Cols
                    getwsh.Cells(Baris + x, Y) = .TextMatrix(x, Y - 1)
                Next Y
            Next x
        End With
        
    '====================================================================================================
    ' rapihin brooooo
    
        'label judul
        If Patok = 31 Then
            .Range("A1:AH1").Merge
            .Range("A1:AH1").horizontalAlignment = xlCenter
            .Range("A1:AH1").verticalAlignment = xlCenter
        ElseIf Patok = 30 Then
            .Range("A1:AG1").Merge
            .Range("A1:AG1").horizontalAlignment = xlCenter
            .Range("A1:AG1").verticalAlignment = xlCenter
        ElseIf Patok = 29 Then
            .Range("A1:AF1").Merge
            .Range("A1:AF1").horizontalAlignment = xlCenter
            .Range("A1:AF1").verticalAlignment = xlCenter
        ElseIf Patok = 28 Then
            .Range("A1:AE1").Merge
            .Range("A1:AE1").horizontalAlignment = xlCenter
            .Range("A1:AE1").verticalAlignment = xlCenter
        End If
                      
        'kolom klinik & tanggal
        .Range("A3:B3").Merge
        .Range("A4:B4").Merge
                      
        'kolom no
        .Range("A6:A7").Merge
        .Range("A6:A7").horizontalAlignment = xlCenter
        .Range("A6:A7").verticalAlignment = xlCenter
        
        'kolom indikator
        .Range("B6:B7").Merge
        .Range("B6:B7").horizontalAlignment = xlCenter
        .Range("B6:B7").verticalAlignment = xlCenter
      
        'kolom Tgl
        If Patok = 31 Then
            .Range("C6:AG6").Merge
            .Range("C6:AG6").horizontalAlignment = xlCenter
            .Range("C6:AG6").verticalAlignment = xlCenter
        ElseIf Patok = 30 Then
            .Range("C6:AF6").Merge
            .Range("C6:AF6").horizontalAlignment = xlCenter
            .Range("C6:AF6").verticalAlignment = xlCenter
        ElseIf Patok = 29 Then
            .Range("C6:AE6").Merge
            .Range("C6:AE6").horizontalAlignment = xlCenter
            .Range("C6:AE6").verticalAlignment = xlCenter
        ElseIf Patok = 28 Then
            .Range("C6:AD6").Merge
            .Range("C6:AD6").horizontalAlignment = xlCenter
            .Range("C6:AD6").verticalAlignment = xlCenter
        End If
      
        'kolom Jml
        If Patok = 31 Then
            .Range("AH6:AH7").Merge
            .Range("AH6:AH7").horizontalAlignment = xlCenter
            .Range("AH6:AH7").verticalAlignment = xlCenter
        ElseIf Patok = 30 Then
            .Range("AG6:AG7").Merge
            .Range("AG6:AG7").horizontalAlignment = xlCenter
            .Range("AG6:AG7").verticalAlignment = xlCenter
        ElseIf Patok = 29 Then
            .Range("AF6:AF7").Merge
            .Range("AF6:AF7").horizontalAlignment = xlCenter
            .Range("AF6:AF7").verticalAlignment = xlCenter
        ElseIf Patok = 28 Then
            .Range("AE6:AE7").Merge
            .Range("AE6:AE7").horizontalAlignment = xlCenter
            .Range("AE6:AE7").verticalAlignment = xlCenter
        End If
          
'        With Worksheets("Sheet1").Range("B2").Borders(xlEdgeBottom)
'        .LineStyle = xlContinuous
'        .Weight = xlThin
'        .ColorIndex = 3
'        End With
'        .Range("A1:A7").Borders xlEdgeBottom
        
        .Columns("A:AH").EntireColumn.AutoFit
        
        
    End With
    
    getapp.Visible = True
    getapp.UserControl = True
End Sub

Private Sub cmdLihat_Click()
If CbKlinik.Text = "" Then
    MsgBox "Maaf klinik masih kosong, silahkan pilih dahulu klinik nya", vbInformation, "Pesan"
    CbKlinik.SetFocus
    Exit Sub
End If

Call BuatGridHarian
Call IndikatorPasien
Call IndikatorJadwalPoli
Call IndikatorJaminan
Call IndikatorTindakLanjut
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub DTPicker1_LostFocus()
DTPicker1 = Format(DTPicker1, "yyyy/MM/dd")
End Sub

Private Sub Form_Load()
    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)

DTPicker1 = Format(Now, "MMM yyyy")

Call IsiComboKlinik
End Sub

Sub IsiComboKlinik()
With CbKlinik
    .Clear
    .AddItem ""
    If dbConn.State = adStateClosed Then dbConn.Open
    If rs.State = adStateOpen Then rs.Close
    strSQL = "SELECT DISTINCT namaruangan FROM dbo.BukuRegisterALL_V WHERE KdInstalasi = '02'"
    rs.Open strSQL, dbConn, adOpenStatic
    If Not rs.EOF Then
        Do While Not rs.EOF
            .AddItem IIf(IsNull(rs!namaRuangan), "", rs!namaRuangan)
        rs.MoveNext
        Loop
    End If
End With
End Sub

Sub BuatGridHarian()
With Grid
    .Rows = 1
    .Rows = 2
    .Rows = 3
    .Cols = 1
    .Cols = 2
    .Cols = 3

    .FixedRows = 2
    .FixedCols = 2

    'Bikin kolom tanggal sesuai jumlah hari dalam satu bulan yg dipilih
    Patok = DateDiff("d", DateSerial(Year(DTPicker1), Month(DTPicker1), 1), DateSerial(Year(DTPicker1), Month(DTPicker1) + 1, 1 - 1)) + 1
    
    'sesuaikan lebar form dengan jumlah tanggal
    If Patok = 31 Then
        Me.Width = 18000
    ElseIf Patok = 30 Then
        Me.Width = 17600
    ElseIf Patok = 29 Then
        Me.Width = 17200
    ElseIf Patok = 28 Then
        Me.Width = 16800
    End If
        
    .Cols = .Cols + Patok

    .ColWidth(0) = 500
    .TextMatrix(0, 0) = "NO"
    
    .ColWidth(1) = 3800
    .TextMatrix(0, 1) = "INDIKATOR"

    .ColWidth(1) = 3800
    .TextMatrix(0, 17) = "Tanggal"

    'Merahin tanggal kalo hari minggu
    For Y = 1 To Patok
        .ColWidth(Y + 1) = 400
        .TextMatrix(1, Y + 1) = Y

        NHari = hari(Weekday(DateSerial(Year(DTPicker1), Month(DTPicker1), Y), vbSunday))
        If LCase(NHari) = "minggu" Then 'beri tanda merah
            .Col = Y + 1
            .Row = 1
            .CellBackColor = vbRed
        End If
    Next Y

    .ColWidth(Patok + 2) = 1000
    .TextMatrix(0, Patok + 2) = "JML"

End With
End Sub

Public Function hari(Nilai As String) As String
    If Nilai = 1 Then
        hari = "Minggu"
    ElseIf Nilai = 2 Then
        hari = "Senin"
    ElseIf Nilai = 3 Then
        hari = "Selasa"
    ElseIf Nilai = 4 Then
        hari = "Rabu"
    ElseIf Nilai = 5 Then
        hari = "Kamis"
    ElseIf Nilai = 6 Then
        hari = "Jum'at"
    ElseIf Nilai = 7 Then
        hari = "Sabtu"
    End If
End Function

Sub IndikatorPasien()

With Grid
    
    'Bikin Baris Pasien
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    
    For Y = 0 To .Cols - 1
        If Y = 0 Then
            .TextMatrix(Pointer, Y) = "1"
        ElseIf Y = 1 Then
            .TextMatrix(Pointer, Y) = "Pasien"
        ElseIf Y > 1 Then
            .Row = Pointer
            .Col = Y
            .CellBackColor = &H8000000F
        End If
    Next Y
    
    'Bikin Baris Pasien Baru
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    Jml = 0
    
    For Y = 1 To .Cols - 1
        
        tgl = Format(Year(DTPicker1) & "/" & Month(DTPicker1) & "/" & .TextMatrix(1, Y), "yyyy/MM/dd")
        
        If Y = 1 Then
            .TextMatrix(Pointer, Y) = "Baru"
        ElseIf Y >= 2 And Y < Grid.Cols - 1 Then
            If dbConn.State = adStateClosed Then dbConn.Open
            If rs.State = adStateOpen Then rs.Close
            strSQL = "select distinct nocm from BukuRegisterALL_V where cast(tglpendaftaran as date) = '" & Format(tgl, "yyyy/MM/dd") & "'  and statuspasienruangan = 'Baru' and namaruangan = '" & CbKlinik & "'"
            rs.Open strSQL, dbConn, adOpenStatic
            If Not rs.EOF Then
                .TextMatrix(Pointer, Y) = rs.RecordCount
                Jml = Jml + rs.RecordCount
            End If
        ElseIf Y = Grid.Cols - 1 Then
            .TextMatrix(Pointer, Y) = Jml
            If Jml = 0 Then .TextMatrix(Pointer, Y) = ""
        End If
    Next Y
    
    'Bikin Baris Pasien Lama
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    Jml = 0
    
    For Y = 1 To .Cols - 1
        
        tgl = Format(Year(DTPicker1) & "/" & Month(DTPicker1) & "/" & .TextMatrix(1, Y), "yyyy/MM/dd")
        
        If Y = 1 Then
            .TextMatrix(Pointer, Y) = "Lama"
        ElseIf Y >= 2 And Y < Grid.Cols - 1 Then
            If dbConn.State = adStateClosed Then dbConn.Open
            If rs.State = adStateOpen Then rs.Close
            strSQL = "select distinct nocm from BukuRegisterALL_V where cast(tglpendaftaran as date) = '" & Format(tgl, "yyyy/MM/dd") & "'  and statuspasienruangan = 'Lama' and namaruangan = '" & CbKlinik & "'"
            rs.Open strSQL, dbConn, adOpenStatic
            If Not rs.EOF Then
                .TextMatrix(Pointer, Y) = rs.RecordCount
                Jml = Jml + rs.RecordCount
            End If
        ElseIf Y = Grid.Cols - 1 Then
            .TextMatrix(Pointer, Y) = Jml
            If Jml = 0 Then .TextMatrix(Pointer, Y) = ""
        End If
    Next Y
    
    'Bikin Baris Jumlah Kunjungan
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    Jml = 0
    
    For Y = 1 To .Cols - 1
                
        If Y = 1 Then
            .TextMatrix(Pointer, Y) = "Jumlah Kunjungan"
        ElseIf Y >= 2 Then
            NBaru = 0
            NLama = 0
            If .TextMatrix(Pointer - 2, Y) = "" Then
                NBaru = 0
            Else
                NBaru = CCur(.TextMatrix(Pointer - 2, Y))
            End If
            
            If .TextMatrix(Pointer - 1, Y) = "" Then
                NLama = 0
            Else
                NLama = CCur(.TextMatrix(Pointer - 1, Y))
            End If
            
            .TextMatrix(Pointer, Y) = CCur(NBaru) + CCur(NLama)
            If .TextMatrix(Pointer, Y) = 0 Then .TextMatrix(Pointer, Y) = ""
        End If
    Next Y
End With
End Sub

Sub IndikatorJadwalPoli()

With Grid
    
    'Bikin Baris Poli
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    
    For Y = 0 To .Cols - 1
        If Y = 0 Then
            .TextMatrix(Pointer, Y) = "2"
        ElseIf Y = 1 Then
            .TextMatrix(Pointer, Y) = "Jadwal Poli (Pagi-Sore)/Jam Mulai Pelayanan Dokter"
        ElseIf Y > 1 Then
            .Row = Pointer
            .Col = Y
            .CellBackColor = &H8000000F
        End If
    Next Y
        
    'Bikin Baris Dokter spesialis
    Pointer = .Rows - 1
        
    If dbConn.State = adStateClosed Then dbConn.Open
    If rs.State = adStateOpen Then rs.Close
    strSQL = "select distinct namajabatan from vindikatorharianpoli where cast(tgl as date) >= '" & Format(DateSerial(Year(DTPicker1), Month(DTPicker1), 1), "yyyy/MM/dd") & "' and cast(tgl as date) <= '" & Format(DateSerial(Year(DTPicker1), Month(DTPicker1) + 1, -1), "yyyy/MM/dd") & "' and namaruangan = '" & CbKlinik & "' and namajabatan like '%Spesialis%'"
    rs.Open strSQL, dbConn, adOpenStatic
    If Not rs.EOF Then
        For x = 1 To rs.RecordCount
            .Rows = .Rows + 1
            Jml = 0
            
            For Y = 1 To .Cols - 1
            
                tgl = Format(Year(DTPicker1) & "/" & Month(DTPicker1) & "/" & .TextMatrix(1, Y), "yyyy/MM/dd")
                
                If Y = 1 Then
                    .TextMatrix(Pointer, Y) = rs!namajabatan
                ElseIf Y >= 2 And Y < Grid.Cols - 1 Then
                    If dbConn.State = adStateClosed Then dbConn.Open
                    If rs2.State = adStateOpen Then rs2.Close
                    strSQL = "select distinct iddokter from vindikatorharianpoli where cast(tgl as date) = '" & Format(tgl, "yyyy/MMM/dd") & "' and namajabatan = '" & .TextMatrix(Pointer, 1) & "' and namaruangan = '" & CbKlinik & "'"
                    rs2.Open strSQL, dbConn, adOpenStatic
                    If Not rs2.EOF Then
                        .TextMatrix(Pointer, Y) = rs2.RecordCount
                        Jml = Jml + rs2.RecordCount
                    End If
                ElseIf Y = Grid.Cols - 1 Then
                    .TextMatrix(Pointer, Y) = Jml
                    If Jml = 0 Then .TextMatrix(Pointer, Y) = ""
                End If
            Next Y
            Pointer = .Rows - 1
            rs.MoveNext
        Next x
    End If
            
    'Bikin Baris Dokter umum
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    Jml = 0
    
    For Y = 1 To .Cols - 1
        
        tgl = Format(Year(DTPicker1) & "/" & Month(DTPicker1) & "/" & .TextMatrix(1, Y), "yyyy/MM/dd")
        
        If Y = 1 Then
            .TextMatrix(Pointer, Y) = "Dokter Umum"
        ElseIf Y >= 2 And Y < Grid.Cols - 1 Then
            If dbConn.State = adStateClosed Then dbConn.Open
            If rs.State = adStateOpen Then rs.Close
            strSQL = "select distinct iddokter from vindikatorharianpoli where cast(tgl as date) = '" & Format(tgl, "yyyy/MM/dd") & "' and namajabatan not like '%Spesialis%' and namaruangan = '" & CbKlinik & "'"
            rs.Open strSQL, dbConn, adOpenStatic
            If Not rs.EOF Then
                .TextMatrix(Pointer, Y) = rs.RecordCount
                Jml = Jml + rs.RecordCount
            End If
        ElseIf Y = Grid.Cols - 1 Then
            .TextMatrix(Pointer, Y) = Jml
            If Jml = 0 Then .TextMatrix(Pointer, Y) = ""
        End If
    Next Y

End With
End Sub

Sub IndikatorJaminan()

With Grid
    
    'Bikin Baris Penjamin
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    
    For Y = 0 To .Cols - 1
        If Y = 0 Then
            .TextMatrix(Pointer, Y) = "3"
        ElseIf Y = 1 Then
            .TextMatrix(Pointer, Y) = "Jaminan"
        ElseIf Y > 1 Then
            .Row = Pointer
            .Col = Y
            .CellBackColor = &H8000000F
        End If
    Next Y
        
    'Bikin Baris Penjamin
    Pointer = .Rows - 1
    Jml = 0
        
    If dbConn.State = adStateClosed Then dbConn.Open
    If rs.State = adStateOpen Then rs.Close
    strSQL = "select distinct namapenjamin from vindikatorharianpenjamin where cast(tgl as date) >= '" & Format(DateSerial(Year(DTPicker1), Month(DTPicker1), 1), "yyyy/MM/dd") & "' and cast(tgl as date) <= '" & Format(DateSerial(Year(DTPicker1), Month(DTPicker1) + 1, -1), "yyyy/MM/dd") & "' and namaruangan = '" & CbKlinik & "' order by namapenjamin"
    rs.Open strSQL, dbConn, adOpenStatic
    If Not rs.EOF Then
        For x = 1 To rs.RecordCount
            .Rows = .Rows + 1
            Jml = 0
            
            For Y = 1 To .Cols - 1
                
                tgl = Format(Year(DTPicker1) & "/" & Month(DTPicker1) & "/" & .TextMatrix(1, Y), "yyyy/MM/dd")
                
                If Y = 1 Then
                    If LCase(rs!namapenjamin) = "sendiri" Then
                        .TextMatrix(Pointer, Y) = "UMUM"
                    Else
                        .TextMatrix(Pointer, Y) = rs!namapenjamin
                    End If
                ElseIf Y >= 2 And Y < Grid.Cols - 1 Then
                    If dbConn.State = adStateClosed Then dbConn.Open
                    If rs2.State = adStateOpen Then rs2.Close
                    
                    If UCase(.TextMatrix(Pointer, 1)) = "UMUM" Then
                        strSQL = "select distinct nocm from vindikatorharianpenjamin where cast(tgl as date) = '" & Format(tgl, "yyyy/MM/dd") & "' and namapenjamin = 'sendiri' and namaruangan = '" & CbKlinik & "' "
                    Else
                        strSQL = "select distinct nocm from vindikatorharianpenjamin where cast(tgl as date) = '" & Format(tgl, "yyyy/MM/dd") & "' and namapenjamin = '" & .TextMatrix(Pointer, 1) & "' and namaruangan = '" & CbKlinik & "' "
                    End If
                    
                    rs2.Open strSQL, dbConn, adOpenStatic
                    If Not rs2.EOF Then
                        .TextMatrix(Pointer, Y) = rs2.RecordCount
                        Jml = Jml + rs2.RecordCount
                    End If
                ElseIf Y = Grid.Cols - 1 Then
                    .TextMatrix(Pointer, Y) = Jml
                    If Jml = 0 Then .TextMatrix(Pointer, Y) = ""
                End If
            Next Y
            Pointer = .Rows - 1
            rs.MoveNext
        Next x
    End If
    
End With
End Sub

Sub IndikatorTindakLanjut()

With Grid
    
    'Bikin Baris Tindak Lanjut
    Pointer = .Rows - 1
    .Rows = .Rows + 1
    
    For Y = 0 To .Cols - 1
        If Y = 0 Then
            .TextMatrix(Pointer, Y) = "4"
        ElseIf Y = 1 Then
            .TextMatrix(Pointer, Y) = "Tindak Lanjut"
        ElseIf Y > 1 Then
            .Row = Pointer
            .Col = Y
            .CellBackColor = &H8000000F
        End If
    Next Y
        
    'Bikin Baris Pulang
    Pointer = .Rows - 1
    Jml = 0
        
    If dbConn.State = adStateClosed Then dbConn.Open
    If rs.State = adStateOpen Then rs.Close
    strSQL = "select distinct statuspulang from BukuRegisterALL_V where cast(tglpendaftaran as date) >= '" & Format(DateSerial(Year(DTPicker1), Month(DTPicker1), 1), "yyyy/MM/dd") & "' and cast(tglpendaftaran as date) <= '" & Format(DateSerial(Year(DTPicker1), Month(DTPicker1) + 1, -1), "yyyy/MM/dd") & "' and namaruangan = '" & CbKlinik & "' order by statuspulang"
    rs.Open strSQL, dbConn, adOpenStatic
    If Not rs.EOF Then
        For x = 1 To rs.RecordCount
            .Rows = .Rows + 1
            Jml = 0
            
            For Y = 1 To .Cols - 1
                
                tgl = Format(Year(DTPicker1) & "/" & Month(DTPicker1) & "/" & .TextMatrix(1, Y), "yyyy/MM/dd")
                
                If Y = 1 Then
                    If IsNull(rs!statuspulang) = True Then
                        .Rows = .Rows - 1
                        Exit For
                    Else
                        .TextMatrix(Pointer, Y) = rs!statuspulang
                    End If
                ElseIf Y >= 2 And Y < Grid.Cols - 1 Then
                    If dbConn.State = adStateClosed Then dbConn.Open
                    If rs2.State = adStateOpen Then rs2.Close
                    strSQL = "select distinct nocm from BukuRegisterALL_V where cast(tglpendaftaran as date) = '" & Format(tgl, "yyyy/MM/dd") & "' and statuspulang = '" & .TextMatrix(Pointer, 1) & "' and namaruangan = '" & CbKlinik & "' "
                    rs2.Open strSQL, dbConn, adOpenStatic
                    If Not rs2.EOF Then
                        .TextMatrix(Pointer, Y) = rs2.RecordCount
                        Jml = Jml + rs2.RecordCount
                    End If
                ElseIf Y = Grid.Cols - 1 Then
                    .TextMatrix(Pointer, Y) = Jml
                    If Jml = 0 Then .TextMatrix(Pointer, Y) = ""
                End If
            Next Y
            Pointer = .Rows - 1
            rs.MoveNext
        Next x
    End If
    
End With
End Sub

