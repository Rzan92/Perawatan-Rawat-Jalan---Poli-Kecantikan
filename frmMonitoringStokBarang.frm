VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form frmMonitoringStokBarang 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Monitoring Stok Barang Medis"
   ClientHeight    =   8235
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12810
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMonitoringStokBarang.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   12810
   Begin VB.CheckBox chkPilihSemua 
      Caption         =   "Pilih semua"
      Height          =   495
      Left            =   240
      TabIndex        =   15
      Top             =   7560
      Width           =   1215
   End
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
      Height          =   855
      Left            =   120
      TabIndex        =   2
      Top             =   7320
      Width           =   12615
      Begin VB.CommandButton cmdPesanBrgRuangan 
         Caption         =   "Pesan Barang &Ruangan"
         Height          =   495
         Left            =   7680
         TabIndex        =   13
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdPesanBrgSupp 
         Caption         =   "Pesan Barang &Supplier"
         Height          =   495
         Left            =   7680
         TabIndex        =   12
         Top             =   240
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CommandButton cmdBatal 
         Caption         =   "&Batal"
         Height          =   495
         Left            =   9240
         TabIndex        =   11
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   10800
         TabIndex        =   10
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Data Bisa Dirubah"
         Height          =   255
         Left            =   1920
         TabIndex        =   18
         Top             =   390
         Width           =   2295
      End
      Begin VB.Label Label1 
         BackColor       =   &H80000018&
         Height          =   255
         Left            =   1560
         TabIndex        =   17
         Top             =   360
         Width           =   255
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Daftar Stok Barang Medis Ruangan"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6135
      Left            =   120
      TabIndex        =   1
      Top             =   1200
      Width           =   12615
      Begin VB.TextBox txtIsi 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Height          =   315
         Left            =   2280
         TabIndex        =   16
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CheckBox chkCheck 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   14
         Top             =   600
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtCariBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   4200
         MaxLength       =   50
         TabIndex        =   6
         Top             =   5640
         Width           =   1680
      End
      Begin VB.TextBox txtCariJenisBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1185
         MaxLength       =   50
         TabIndex        =   5
         Top             =   5640
         Width           =   1680
      End
      Begin VB.TextBox txtCariAsalBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   7185
         MaxLength       =   50
         TabIndex        =   4
         Top             =   5640
         Width           =   1680
      End
      Begin MSFlexGridLib.MSFlexGrid fxDaftarStokBarangRuangan 
         Height          =   5055
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   12375
         _ExtentX        =   21828
         _ExtentY        =   8916
         _Version        =   393216
         FixedCols       =   0
         AllowUserResizing=   1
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
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         Caption         =   "Nama Barang"
         Height          =   210
         Index           =   6
         Left            =   3000
         TabIndex        =   9
         Top             =   5685
         Width           =   1065
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Barang"
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   5685
         Width           =   1005
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         Caption         =   "Asal Barang"
         Height          =   210
         Index           =   1
         Left            =   6120
         TabIndex        =   7
         Top             =   5685
         Width           =   930
      End
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   0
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
      Height          =   975
      Left            =   10920
      Picture         =   "frmMonitoringStokBarang.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmMonitoringStokBarang.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10815
   End
End
Attribute VB_Name = "frmMonitoringStokBarang"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim bolCekStokPesanBarang As Boolean
Dim bolCekStokPesanBarangmedis As Boolean
Dim listKdBarang() As String
Dim listKdAsalBarang() As String
Dim listNamaBarang() As String
Dim listSatuan() As String
Dim index As Integer
Private Sub chkPilihSemua_Click()
Dim i As Integer
With fxDaftarStokBarangRuangan
    For i = 1 To .Rows - 1
        If chkPilihSemua.Value = vbUnchecked Then
            .TextMatrix(i, 0) = ""
        Else
            .TextMatrix(i, 0) = Chr$(187)
        End If

    Next i
End With
End Sub

Private Sub chkCheck_Click()
On Error GoTo errLoad
    If chkCheck.Value = vbChecked Then
    
        fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 0) = Chr$(187)
        fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 20) = 1
        listKdBarang(index) = fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 2)
        listKdAsalBarang(index) = fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 11)
        listNamaBarang(index) = fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 3)
        listSatuan(index) = fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 17)
        index = index + 1
        Exit Sub
    Else
        fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 0) = ""
        fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 20) = 0
        Dim i As Integer
        Dim j As Integer
        For i = 0 To index
            If (listKdBarang(i) = fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 2) And listKdAsalBarang(i) = fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 11)) Then
                For j = i To index
                    listKdBarang(j) = listKdBarang(j + 1)
                    listKdAsalBarang(j) = listKdAsalBarang(j + 1)
                    listSatuan(j) = listSatuan(j + 1)
                    listNamaBarang(j) = listNamaBarang(j + 1)
                Next j
                index = index - 1
                Exit For
            End If
        Next i
    Exit Sub
    End If
    
errLoad:
    msubPesanError
End Sub

Private Sub chkCheck_LostFocus()
    chkCheck.Visible = False
    
End Sub

Private Sub cmdBatal_Click()
    txtCariJenisBarang.Text = ""
    txtCariBarang.Text = ""
    txtCariAsalBarang.Text = ""
    Call subLoadFgSource
    ReDim listKdAsalBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listKdBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listNamaBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listSatuan(fxDaftarStokBarangRuangan.Rows)
End Sub

Private Sub cmdPesanBrgRuangan_Click()
Dim m As Integer
On Error GoTo errLoad
    'If fxDaftarStokBarangRuangan = "" Then Exit Sub
    bolCekStokPesanBarang = True
    If bolStatusFIFO = True Then
        With fxDaftarStokBarangRuangan
            For m = 1 To .Rows - 1
                If fxDaftarStokBarangRuangan.TextMatrix(m, 0) <> "" Then
                    strNoTerima = fxDaftarStokBarangRuangan.TextMatrix(m, 18)
                End If
            Next m
        End With
    End If
'    If (GetSettingGLobal("KdInstalasiFarmasi") = mstrKdInstalasiLogin) Then
'        With frmPemesanankeSupplier
'            .Show
'            Dim i As Integer
'            Dim countRow As Integer
'            countRow = 0
'            For i = 0 To index
'                If (listKdBarang(i) <> "" And listKdAsalBarang(i) <> "") Then
'                countRow = countRow + 1
'                    strSQL = "SELECT top 1 MasterBarang.KdBarang, MasterBarang.KdPabrik, StrukTerima.KdSupplier " & _
'                             "FROM MasterBarang INNER JOIN DetailTerimaBarang ON " & _
'                             "MasterBarang.KdBarang = DetailTerimaBarang.KdBarang INNER JOIN " & _
'                             "StrukTerima ON DetailTerimaBarang.NoTerima = StrukTerima.NoTerima " & _
'                             "WHERE (MasterBarang.KdBarang = '" & listKdBarang(i) & "') And DetailTerimaBarang.kdAsal = '" & listKdAsalBarang(i) & "' order by StrukTerima.noterima desc"
'                    Call msubRecFO(rsC, strSQL)
'
'                    strSQL = "select  * " & _
'                             " from V_CariBarangMedisfifo " & _
'                             " where kdbarang = '" & listKdBarang(i) & "' And KdRuangan='" & mstrKdRuangan & "' "
'                    Call msubRecFO(rsD, strSQL)
'                        If rsD.EOF = False Then
'
'                            If rsC.EOF = False Then
'                                .dcPabrik.BoundText = IIf(IsNull(rsC("kdPabrik").Value), "", rsC("kdPabrik").Value)
'                                .dcSupplier.BoundText = IIf(IsNull(rsC("kdSupplier").Value), "", rsC("kdSupplier").Value)
'                            Else
'                                .dcPabrik.BoundText = ""
'                                .dcSupplier.BoundText = ""
'                            End If
'
'                            '.dcSumberDana.BoundText = dgBrg.Columns(10).value
'                            .fgData.TextMatrix(countRow, 0) = listKdBarang(i)
'                            .fgData.TextMatrix(countRow, 1) = listNamaBarang(i)
'                            strSQL10 = "SELECT * FROM dbo.AsalBarang WHERE KdAsal='" & listKdAsalBarang(i) & "'"
'                            Call msubRecFO(rsAplikasi, strSQL10)
'                            .fgData.TextMatrix(countRow, 2) = rsAplikasi("NamaAsal")
'                            If rsD.EOF = False Then
'                                .fgData.TextMatrix(countRow, 3) = IIf(IsNull(rsD("Satuan").Value), "", rsD("Satuan").Value)
'                                .fgData.TextMatrix(countRow, 6) = IIf(IsNull(rsD("Discount").Value), "", rsD("Discount").Value)
'                            Else
'                                .fgData.TextMatrix(countRow, 3) = ""
'                                .fgData.TextMatrix(countRow, 6) = ""
'                            End If
'                            .fgData.TextMatrix(countRow, 4) = 1
'                            .fgData.TextMatrix(countRow, 7) = listKdAsalBarang(i)
'                            .fgData.Rows = .fgData.Rows + 1
'                      End If
'                End If
'            Next i
'        End With
'    Else
        With frmPemesananBarang
            .Show
'        If mstrKdInstalasiLogin = "07" And mstrKdRuangan <> "701" Then
'            .dcRuanganTujuan.BoundText = "701"
'        ElseIf mstrKdInstalasiLogin = "02" Then
'            .dcRuanganTujuan.BoundText = "702"
'        Else
'            .dcRuanganTujuan.BoundText = "701"
'        End If
            Dim a As Integer
            a = 1

            If (GetSettingGLobal("KdRuanganApotik") <> mstrKdRuangan) Then
                .dcStatusBarang.BoundText = GetSettingGLobal("KdKelompokBarangMedis")
            End If
            
            For m = 1 To fxDaftarStokBarangRuangan.Rows - 1 ' fxDaftarStokBarangRuangan.Rows - 1
                 If fxDaftarStokBarangRuangan.TextMatrix(m, 0) = Chr$(187) Then
                    If (bolStatusFIFO = True) Then
                        strSQL = "select JmlStokOnHand from stokRuanganFIFO where kdBarang='" & fxDaftarStokBarangRuangan.TextMatrix(m, 2) & "' and kdRUangan='" & .dcRuanganTujuan.BoundText & "' and kdasal='" & fxDaftarStokBarangRuangan.TextMatrix(m, 11) & "' "
                    ElseIf (bolStatusFIFO = False) Then
                        strSQL = "select JmlStokOnHand from stokRuangan where kdBarang='" & fxDaftarStokBarangRuangan.TextMatrix(m, 2) & "' and kdRUangan='" & .dcRuanganTujuan.BoundText & "' and kdasal='" & fxDaftarStokBarangRuangan.TextMatrix(m, 11) & "'"
                    End If
    
'                    strSQL = "select JmlStokOnHand from stokRuanganFIFO where kdBarang='" & fxDaftarStokBarangRuangan.TextMatrix(m, 2) & "' and kdRUangan='" & .dcRuanganTujuan.BoundText & "' and kdasal='" & fxDaftarStokBarangRuangan.TextMatrix(m, 11) & "' "
                    Call msubRecFO(rs, strSQL)
                    
                    .fgData.TextMatrix(a, 0) = fxDaftarStokBarangRuangan.TextMatrix(m, 3)
                    If rs.EOF = True Then
                        .fgData.TextMatrix(a, 1) = 0
                    Else
                        .fgData.TextMatrix(a, 1) = rs("JmlStokOnHand").Value
                    End If
                    '.fgData.TextMatrix(a, 1) = fxDaftarStokBarangRuangan.TextMatrix(m, 6)
                    .fgData.TextMatrix(a, 3) = fxDaftarStokBarangRuangan.TextMatrix(m, 17)
                    .fgData.TextMatrix(a, 4) = fxDaftarStokBarangRuangan.TextMatrix(m, 2)
                    .fgData.TextMatrix(a, 6) = fxDaftarStokBarangRuangan.TextMatrix(m, 11)
                    a = a + 1
                    .fgData.Rows = .fgData.Rows + 1
                    .fgData.SetFocus
                    .fgData.Col = 2
                    
                End If
            Next m
            .dcStatusBarang.Enabled = False
            bolCekStokPesanBarang = True
            bolCekStokPesanBarangmedis = True
        End With
'    End If
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub Form_Load()
On Error GoTo errLoad
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)
    ReDim listKdAsalBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listKdBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listNamaBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listSatuan(fxDaftarStokBarangRuangan.Rows)
    Call subLoadFgSource
    ReDim listKdAsalBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listKdBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listNamaBarang(fxDaftarStokBarangRuangan.Rows)
    ReDim listSatuan(fxDaftarStokBarangRuangan.Rows)
errLoad:
End Sub

Private Sub subclear_Grid()
    Dim i As Integer
    With fxDaftarStokBarangRuangan
        .Clear
        .Rows = 2
        .Cols = 21
        .ColWidth(0) = 400
        .ColWidth(1) = 0 'NamaRuangan
        .ColWidth(2) = 1200 'KdBarang
        .ColAlignment(2) = flexAlignLeftCenter
        .ColWidth(3) = 3600 'NamaBarang
        .ColWidth(4) = 1300 'AsalBarang
        .ColWidth(5) = 900 'JmlMinimum
        .ColWidth(6) = 1000 'JmlStok
        .ColWidth(7) = 0 'JmlStokOnHand
        .ColWidth(8) = 1500 'JenisBarang
        .ColWidth(9) = 0 'Lokasi
        .ColWidth(10) = 0    'Kekuatan
        .ColWidth(11) = 0    'KdAsal
        .ColWidth(12) = 0  'KdDetailJenisBarang
        .ColWidth(13) = 0  'KdRuangan
        .ColWidth(14) = 0 'HargaNetto
        .ColWidth(15) = 0  'Discount
        .ColWidth(16) = 0 'KdSatuanJmlB
        .ColWidth(17) = 1200 'Satuan
        .ColWidth(18) = 0 'NoTerima
        .ColWidth(19) = 850 'JmlMax
        .ColWidth(20) = 0
        
        Call SetGridPesanMenu
    End With
    
End Sub

Private Sub SetGridPesanMenu()
    On Error Resume Next
    Dim i As Integer
    With fxDaftarStokBarangRuangan
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "NamaRuangan"
        .TextMatrix(0, 2) = "KdBarang"
        .TextMatrix(0, 3) = "NamaBarang"
        .TextMatrix(0, 4) = "AsalBarang"
        .TextMatrix(0, 5) = "JmlMinimum"
        .TextMatrix(0, 6) = "JmlStok"
        .TextMatrix(0, 7) = "JmlStokOnHand"
        .TextMatrix(0, 8) = "JenisBarang"
        .TextMatrix(0, 9) = "Lokasi"
        .TextMatrix(0, 10) = "Kekuatan"
        .TextMatrix(0, 11) = "KdAsal"
        .TextMatrix(0, 12) = "KdDetailJenisBarang"
        .TextMatrix(0, 13) = "KdRuangan"
        .TextMatrix(0, 14) = "HargaNetto"
        .TextMatrix(0, 15) = "Discount"
        .TextMatrix(0, 16) = "KdSatuanJmlB"
        .TextMatrix(0, 17) = "Satuan"
        .TextMatrix(0, 18) = "NoTerima"
        .TextMatrix(0, 19) = "JmlMax"
        .TextMatrix(0, 20) = ""
    End With
End Sub

Sub subLoadFgSource()
    Dim i As Integer
    On Error GoTo errLoad
    If bolStatusFIFO = True Then
        
            strSQL = "SELECT * " & _
                     " FROM V_AmbilStockBarangFIFO " & _
                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
       
    Else
'        If dcRuangan.Text = "" Then
            strSQL = "SELECT * " & _
                     " FROM V_AmbilStockBarang " & _
                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
'        Else
'            strSQL = "SELECT * " & _
'                     " FROM V_AmbilStockBarang " & _
'                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
'        End If
    End If
    
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Call subclear_Grid
    fxDaftarStokBarangRuangan.Rows = rs.RecordCount + 1
    
    For i = 1 To rs.RecordCount
    With fxDaftarStokBarangRuangan
        Dim k As Integer
        .TextMatrix(i, 0) = ""
        For k = 0 To index
            If (listKdBarang(k) = IIf(IsNull(rs.Fields(1).Value), 0, rs.Fields(1)) And listKdAsalBarang(k) = IIf(IsNull(rs.Fields(10).Value), 0, rs.Fields(10))) Then
                .TextMatrix(i, 0) = Chr$(187)
                Exit For
            End If
        Next k
        
        .TextMatrix(i, 1) = IIf(IsNull(rs.Fields(0).Value), 0, rs.Fields(0))
        .TextMatrix(i, 2) = IIf(IsNull(rs.Fields(1).Value), 0, rs.Fields(1))
        .TextMatrix(i, 3) = IIf(IsNull(rs.Fields(2).Value), 0, rs.Fields(2))
        .TextMatrix(i, 4) = IIf(IsNull(rs.Fields(3).Value), 0, rs.Fields(3))

        .TextMatrix(i, 5) = IIf(IsNull(rs.Fields(4).Value), "-", rs.Fields(4))
        .TextMatrix(i, 6) = IIf(IsNull(rs.Fields(5).Value), "-", rs.Fields(5))
        .TextMatrix(i, 7) = IIf(IsNull(rs.Fields(6).Value), 0, rs.Fields(6))
        .TextMatrix(i, 8) = IIf(IsNull(rs.Fields(7).Value), "-", rs.Fields(7))
        .TextMatrix(i, 9) = IIf(IsNull(rs.Fields(8).Value), "-", rs.Fields(8))
        .TextMatrix(i, 10) = IIf(IsNull(rs.Fields(9).Value), "-", rs.Fields(9))
        .TextMatrix(i, 11) = IIf(IsNull(rs.Fields(10).Value), 0, rs.Fields(10))
        .TextMatrix(i, 12) = IIf(IsNull(rs.Fields(11).Value), "-", rs.Fields(11))
        .TextMatrix(i, 13) = IIf(IsNull(rs.Fields(12).Value), 0, rs.Fields(12))

        .TextMatrix(i, 14) = IIf(IsNull(rs.Fields(13).Value), 0, rs.Fields(13))
        .TextMatrix(i, 15) = IIf(IsNull(rs.Fields(14).Value), 0, rs.Fields(14))
        .TextMatrix(i, 16) = IIf(IsNull(rs.Fields(15).Value), 0, rs.Fields(15))
        .TextMatrix(i, 17) = IIf(IsNull(rs.Fields(16).Value), "-", rs.Fields(16))

        .TextMatrix(i, 18) = IIf(IsNull(rs.Fields(17).Value), "-", rs.Fields(17))
        .TextMatrix(i, 19) = IIf(IsNull(rs.Fields(18).Value), "-", rs.Fields(18))
        .TextMatrix(i, 20) = 1
        
        .Row = i
        .Col = 5
        .CellBackColor = &H80000018
        
        .Row = i
        .Col = 19
        .CellBackColor = &H80000018

        'lblJmlData.Caption = 0 & " / " & .ApproxCount & " Data"
    End With
    rs.MoveNext
    Next i
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub fxDaftarStokBarangRuangan_Click()
On Error GoTo hell
    If fxDaftarStokBarangRuangan.Rows = 1 Then Exit Sub
    If fxDaftarStokBarangRuangan.Col = 0 Then
        chkCheck.Visible = True
        chkCheck.Top = fxDaftarStokBarangRuangan.RowPos(fxDaftarStokBarangRuangan.Row) + 375
        Dim intChk As Integer
        intChk = ((fxDaftarStokBarangRuangan.ColPos(fxDaftarStokBarangRuangan.Col + 1) - fxDaftarStokBarangRuangan.ColPos(fxDaftarStokBarangRuangan.Col)) / 2)
        chkCheck.Left = fxDaftarStokBarangRuangan.ColPos(fxDaftarStokBarangRuangan.Col) + intChk - 10 ' - 250  '+ intChk
        chkCheck.SetFocus
        'If fxDaftarStokBarangRuangan.Col <> 0 Then
            If fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 0) <> "" Then
                chkCheck.Value = 1
            Else
                chkCheck.Value = 0
            End If
        'End If
    End If
hell:
End Sub

Private Sub fxDaftarStokBarangRuangan_KeyPress(KeyAscii As Integer)
On Error GoTo errLoad
    txtIsi.Text = ""
'    If Not (KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ Or KeyAscii = 32 Or KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeySpace Or KeyAscii = Asc(",")) Then
'        KeyAscii = 0
'        Exit Sub
'
        Select Case fxDaftarStokBarangRuangan.Col
            Case 5 'Jumlah
                If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack) Then KeyAscii = 0: Exit Sub
                txtIsi.MaxLength = 8
                Call SubLoadText
                txtIsi.Text = Chr(KeyAscii)
                txtIsi.SelStart = Len(txtIsi.Text)
                
            Case 19 'Jumlah
                If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack) Then KeyAscii = 0: Exit Sub
                txtIsi.MaxLength = 8
                Call SubLoadText
                txtIsi.Text = Chr(KeyAscii)
                txtIsi.SelStart = Len(txtIsi.Text)

        End Select
'    End If
Exit Sub
errLoad:
    Call msubPesanError
End Sub


Private Sub SubLoadText()
    Dim i As Integer
    txtIsi.Left = fxDaftarStokBarangRuangan.Left
    For i = 0 To fxDaftarStokBarangRuangan.Col - 1
        txtIsi.Left = txtIsi.Left + fxDaftarStokBarangRuangan.ColWidth(i)
    Next i
    txtIsi.Visible = True
    txtIsi.Top = fxDaftarStokBarangRuangan.Top - 7

    For i = 0 To fxDaftarStokBarangRuangan.Row - 1
        txtIsi.Top = txtIsi.Top + fxDaftarStokBarangRuangan.RowHeight(i)
    Next i

    If fxDaftarStokBarangRuangan.TopRow > 1 Then
        txtIsi.Top = txtIsi.Top - ((fxDaftarStokBarangRuangan.TopRow - 1) * fxDaftarStokBarangRuangan.RowHeight(1))
    End If

    txtIsi.Width = fxDaftarStokBarangRuangan.ColWidth(fxDaftarStokBarangRuangan.Col)
    txtIsi.Height = fxDaftarStokBarangRuangan.RowHeight(fxDaftarStokBarangRuangan.Row)

    txtIsi.Visible = True
    txtIsi.SelStart = Len(txtIsi.Text)
    txtIsi.SetFocus
End Sub
Private Sub txtCariAsalBarang_Change()
On Error GoTo errLoad
    Call subLoadFgSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtCariAsalBarang_KeyPress(KeyAscii As Integer)
    If (KeyAscii = 39) Then KeyAscii = 0
End Sub

Private Sub txtCariBarang_Change()
On Error GoTo errLoad
    Call subLoadFgSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtCariBarang_KeyPress(KeyAscii As Integer)
    If (KeyAscii = 39) Then KeyAscii = 0
End Sub

Private Sub txtCariJenisBarang_Change()
On Error GoTo errLoad
    Call subLoadFgSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtCariJenisBarang_KeyPress(KeyAscii As Integer)
    If (KeyAscii = 39) Then KeyAscii = 0
End Sub

'-------------- Dayz
Private Sub txtIsi_KeyPress(KeyAscii As Integer)
    Dim i As Integer
    On Error GoTo errLoad
    If KeyAscii = 13 Then
        Select Case fxDaftarStokBarangRuangan.Col
            Case 5
                If (Trim(txtIsi.Text) = "") Then txtIsi.Text = 0
                If txtIsi.Text = 0 Then MsgBox "Jumlah tidak boleh Kosong ?", vbCritical, "Validasi": Exit Sub
                fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, fxDaftarStokBarangRuangan.Col) = txtIsi.Text
                fxDaftarStokBarangRuangan.Col = 6
                
                If bolStatusFIFO = True Then
                    dbConn.Execute "Update StokRuanganFIFO set JmlMinimum = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 5) & "' " & _
                                   "Where KdBarang = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 2) & "' " & _
                                   "and NoTerima = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 18) & "' " & _
                                   "and KdAsal = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 11) & "' " & _
                                   "and KdRuangan = '" & mstrKdRuangan & "'"
                Else
                    dbConn.Execute "Update StokRuangan set JmlMinimum = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 5) & "' " & _
                                   "Where KdBarang = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 2) & "' " & _
                                   "and KdAsal = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 11) & "' " & _
                                   "and KdRuangan = '" & mstrKdRuangan & "'"
                End If

            Case 19
                If (Trim(txtIsi.Text) = "") Then txtIsi.Text = 0
                If txtIsi.Text = 0 Then MsgBox "Jumlah tidak boleh Kosong ?", vbCritical, "Validasi": Exit Sub
                fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, fxDaftarStokBarangRuangan.Col) = txtIsi.Text
                fxDaftarStokBarangRuangan.Col = 19

                If bolStatusFIFO = True Then
                    dbConn.Execute "Update StokRuanganFIFO set JmlMax = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 19) & "' " & _
                                   "Where KdBarang = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 2) & "' " & _
                                   "and NoTerima = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 18) & "' " & _
                                   "and KdAsal = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 11) & "' " & _
                                   "and KdRuangan = '" & mstrKdRuangan & "'"
                Else
                    dbConn.Execute "Update StokRuangan set JmlMax = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 19) & "' " & _
                                   "Where KdBarang = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 2) & "' " & _
                                   "and KdAsal = '" & fxDaftarStokBarangRuangan.TextMatrix(fxDaftarStokBarangRuangan.Row, 11) & "' " & _
                                   "and KdRuangan = '" & mstrKdRuangan & "'"
                End If

        End Select

        txtIsi.Visible = False
        
        
        If fxDaftarStokBarangRuangan.RowPos(fxDaftarStokBarangRuangan.Row) >= fxDaftarStokBarangRuangan.Height - 360 Then
            fxDaftarStokBarangRuangan.SetFocus
            SendKeys "{DOWN}"
            Exit Sub
        End If
        fxDaftarStokBarangRuangan.SetFocus
    End If

    If fxDaftarStokBarangRuangan.Col = 5 Or fxDaftarStokBarangRuangan.Col = 6 Then
        If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = Asc(",")) Then KeyAscii = 0
    End If

    Exit Sub
errLoad:
    Call msubPesanError
End Sub
