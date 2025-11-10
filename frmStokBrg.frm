VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmStokBrg 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Stok Barang Ruangan"
   ClientHeight    =   9030
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13140
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmStokBrg.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9030
   ScaleWidth      =   13140
   Begin VB.Frame Frame3 
      Height          =   855
      Left            =   0
      TabIndex        =   12
      Top             =   8160
      Width           =   13095
      Begin MSDataListLib.DataCombo dcRuangan 
         Height          =   330
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Visible         =   0   'False
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.CheckBox chkRuangan 
         Caption         =   "Monitoring stok Ruangan"
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   120
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.CommandButton cmdPesan 
         Caption         =   "Pesan Barang"
         Height          =   495
         Left            =   5760
         TabIndex        =   28
         Top             =   240
         Width           =   1815
      End
      Begin VB.CommandButton cmdBatal 
         Caption         =   "&Batal"
         Height          =   495
         Left            =   9480
         TabIndex        =   10
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdCetak 
         Caption         =   "C&etak"
         Height          =   495
         Left            =   7680
         TabIndex        =   9
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   11280
         TabIndex        =   11
         Top             =   240
         Width           =   1635
      End
      Begin VB.Label Label9 
         Caption         =   "Dibawah Stok Minimum"
         Height          =   255
         Left            =   3360
         TabIndex        =   35
         Top             =   520
         Width           =   2295
      End
      Begin VB.Label Label8 
         Caption         =   "Mendekati Stok Minimum"
         Height          =   255
         Left            =   3360
         TabIndex        =   34
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label Label7 
         BackColor       =   &H000000FF&
         Height          =   255
         Left            =   3000
         TabIndex        =   33
         Top             =   480
         Width           =   255
      End
      Begin VB.Label Label6 
         BackColor       =   &H0000FFFF&
         Height          =   255
         Left            =   3000
         TabIndex        =   32
         Top             =   240
         Width           =   255
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Daftar Stok Barang Ruangan"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5655
      Left            =   0
      TabIndex        =   13
      Top             =   2520
      Width           =   13095
      Begin VB.CheckBox chkStokGlobal 
         Caption         =   "Stok Global"
         Height          =   375
         Left            =   9120
         TabIndex        =   27
         Top             =   5160
         Width           =   1335
      End
      Begin VB.TextBox txtCariAsalBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   7185
         MaxLength       =   50
         TabIndex        =   8
         Top             =   5160
         Width           =   1680
      End
      Begin VB.TextBox txtCariJenisBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1305
         MaxLength       =   50
         TabIndex        =   7
         Top             =   5160
         Width           =   1680
      End
      Begin VB.TextBox txtCariBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   4305
         MaxLength       =   50
         TabIndex        =   6
         Top             =   5160
         Width           =   1680
      End
      Begin VB.Frame frameDataBrg 
         Caption         =   "Data Barang"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Left            =   840
         TabIndex        =   19
         Top             =   1080
         Visible         =   0   'False
         Width           =   8775
         Begin MSDataGridLib.DataGrid dgBarang 
            Height          =   1935
            Left            =   240
            TabIndex        =   1
            Top             =   480
            Width           =   8295
            _ExtentX        =   14631
            _ExtentY        =   3413
            _Version        =   393216
            AllowUpdate     =   0   'False
            Appearance      =   0
            HeadLines       =   1
            RowHeight       =   15
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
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
               BeginProperty Column00 
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
      End
      Begin MSFlexGridLib.MSFlexGrid dgBrg 
         Height          =   4815
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   8493
         _Version        =   393216
         FixedCols       =   0
         BackColorBkg    =   -2147483633
         FocusRect       =   2
         HighLight       =   2
         Appearance      =   0
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         Caption         =   "Asal Barang"
         Height          =   210
         Index           =   1
         Left            =   6120
         TabIndex        =   24
         Top             =   5205
         Width           =   930
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Barang"
         Height          =   210
         Index           =   0
         Left            =   240
         TabIndex        =   23
         Top             =   5205
         Width           =   1005
      End
      Begin VB.Label lblJmlData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Jumlah Barang"
         ForeColor       =   &H00FF0000&
         Height          =   210
         Left            =   11760
         TabIndex        =   22
         Top             =   5220
         Width           =   1170
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         Caption         =   "Nama Barang"
         Height          =   210
         Index           =   6
         Left            =   3120
         TabIndex        =   21
         Top             =   5205
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   14
      Top             =   960
      Width           =   13095
      Begin VB.TextBox txtKdBarang 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3840
         MaxLength       =   50
         TabIndex        =   26
         Text            =   "txtkdbarang"
         Top             =   60
         Visible         =   0   'False
         Width           =   1920
      End
      Begin VB.TextBox txtLokasi 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   10680
         MaxLength       =   50
         TabIndex        =   5
         Top             =   480
         Width           =   2295
      End
      Begin VB.TextBox txtNamaBrg 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   240
         TabIndex        =   0
         Top             =   480
         Width           =   6255
      End
      Begin VB.TextBox txtJmlStok 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   9840
         TabIndex        =   4
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtJmlMin 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   9000
         TabIndex        =   3
         Top             =   480
         Width           =   735
      End
      Begin MSDataListLib.DataCombo dcAsalBrg 
         Height          =   330
         Left            =   6600
         TabIndex        =   2
         Top             =   480
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         Appearance      =   0
         Style           =   2
         Text            =   ""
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Lokasi"
         Height          =   210
         Left            =   10680
         TabIndex        =   20
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Asal Barang"
         Height          =   210
         Left            =   6600
         TabIndex        =   18
         Top             =   240
         Width           =   930
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Jml. Stok"
         Height          =   210
         Left            =   9840
         TabIndex        =   17
         Top             =   240
         Width           =   750
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Jml. Min"
         Height          =   210
         Left            =   9000
         TabIndex        =   16
         Top             =   240
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nama Barang"
         Height          =   210
         Left            =   240
         TabIndex        =   15
         Top             =   240
         Width           =   1065
      End
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   25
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
   Begin VB.Frame Frame4 
      Height          =   615
      Left            =   0
      TabIndex        =   36
      Top             =   1920
      Width           =   8415
      Begin VB.OptionButton optStokMendekatiMin 
         Caption         =   "Stok Mendekati Minimum"
         Height          =   210
         Left            =   2280
         TabIndex        =   39
         Top             =   240
         Width           =   2655
      End
      Begin VB.OptionButton optStokBawahMin 
         Caption         =   "Stok Dibawah Jumlah Minimum"
         Height          =   210
         Left            =   5400
         TabIndex        =   38
         Top             =   240
         Width           =   2895
      End
      Begin VB.OptionButton optSemua 
         Caption         =   "Semua Stok"
         Height          =   210
         Left            =   120
         TabIndex        =   37
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   11280
      Picture         =   "frmStokBrg.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmStokBrg.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmStokBrg.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   11295
   End
End
Attribute VB_Name = "frmStokBrg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strFilter As String
Dim strkdbarang As String
Dim intJmlBarang As Integer
Dim kodebarang As String
Dim kodeasal As String
Dim tempbolTampil As Boolean
Dim checkBool As Boolean
Dim i As Integer
Dim strBatasMinimum As Integer
Dim strJumlahMinimum As Integer

Private Sub chkRuangan_Click()
    If chkRuangan.value = vbUnchecked Then
        dcRuangan.Text = ""
        dcRuangan.Enabled = False
    Else
        dcRuangan.Enabled = True
        dcRuangan.SetFocus
    End If
End Sub

Private Sub chkStokGlobal_Click()
    Call subLoadGridSource
End Sub

Private Sub cmdBatal_Click()
    txtNamaBrg.Text = ""
    dcAsalBrg.Text = ""
    txtJmlMin.Text = ""
    txtJmlStok.Text = ""
    txtLokasi.Text = ""
    frameDataBrg.Visible = False
'    txtCariBarang.Text = ""
'    txtCariAsalBarang.Text = ""
'    txtCariJenisBarang.Text = ""
    Call subLoadGridSource
End Sub

Private Sub cmdCetak_Click()
    On Error GoTo hell
If dgBrg.Rows <= 1 Then Exit Sub
If chkRuangan.value = vbChecked Then
    mstrNamaRuanganMonitoring = dcRuangan.Text
    
End If
    vLaporan = ""
    If MsgBox("Apakah Anda Ingin Langsung Mencetak Laporan?" & vbNewLine & "Pilih No Jika Ingin Ditampilkan Terlebih Dahulu", vbYesNo, "Medifirst2000 - Cetak Laporan") = vbNo Then vLaporan = "view"
'    If bolStatusFIFO = True Then
'        If chkRuangan.Value = 1 And dcRuangan.Text <> "" Then
'            strSQL = "SELECT NamaRuangan, KdBarang, NamaBarang,NamaAsal,MAX(JmlMinimum) AS JmlMinimum,SUM(JmlStok) AS JmlStok,DetailJenisBarang,MAX(Lokasi) AS Lokasi,KeKuatan,KdAsal,KdDetailJenisBarang,KdRuangan,MAX(HargaNetto1) AS HargaNetto1,Discount,KdSatuanJmlB,SatuanJmlB,SatuanJmlK FROM V_StokNHargaGlobalFIFO  WHERE NamaBarang LIKE '%" & txtCariBarang & "%' AND DetailJenisBarang LIKE '%" & txtCariJenisBarang & "%' AND NamaAsal LIKE '%" & txtCariAsalBarang & "%' and KdRuangan='" & dcRuangan.BoundText & "' GROUP BY NamaRuangan, KdBarang, NamaBarang,NamaAsal,DetailJenisBarang,KeKuatan,KdAsal,KdDetailJenisBarang,KdRuangan,Discount,KdSatuanJmlB,SatuanJmlB,SatuanJmlK order by NamaBarang"
'        Else
'            strSQL = "SELECT NamaRuangan, KdBarang, NamaBarang,NamaAsal,MAX(JmlMinimum) AS JmlMinimum,SUM(JmlStok) AS JmlStok,DetailJenisBarang,MAX(Lokasi) AS Lokasi,KeKuatan,KdAsal,KdDetailJenisBarang,KdRuangan,MAX(HargaNetto1) AS HargaNetto1,Discount,KdSatuanJmlB,SatuanJmlB,SatuanJmlK FROM V_StokNHargaGlobalFIFO  WHERE NamaBarang LIKE '%" & txtCariBarang & "%' AND DetailJenisBarang LIKE '%" & txtCariJenisBarang & "%' AND NamaAsal LIKE '%" & txtCariAsalBarang & "%' and KdRuangan='" & mstrKdRuangan & "' GROUP BY NamaRuangan, KdBarang, NamaBarang,NamaAsal,DetailJenisBarang,KeKuatan,KdAsal,KdDetailJenisBarang,KdRuangan,Discount,KdSatuanJmlB,SatuanJmlB,SatuanJmlK order by NamaBarang"
'        End If

'    Else
'         If chkRuangan.Value = 1 And dcRuangan.Text <> "" Then
'            strSQL = "SELECT * " & _
'                     " FROM V_AmbilStockBarang " & _
'                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
'         Else
'           strSQL = "SELECT * " & _
'                    " FROM V_AmbilStockBarang " & _
'                    " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
'         End If
'    End If
    frm_cetak_stokBarang.Show
    Exit Sub
hell:
End Sub

Private Sub cmdHapus_Click()
    On Error GoTo a:
    Dim msg As String
    If dgBrg.Row = -1 Then Exit Sub
    If txtKdBarang = "" Then
        MsgBox "Pilih Dulu data yamg mau di hapus", vbInformation, "Informasi"
        Exit Sub
    End If
    msg = MsgBox("Apakah Benar Data akan di hapus", vbQuestion + vbYesNo, "Konfirmasi")
    If msg = vbYes Then
        strSQL = "delete StokRuangan where KdBarang='" & txtKdBarang & "' and KdAsal='" & dcAsalBrg.BoundText & "' and KdRuangan='" & mstrKdRuangan & "'"
        dbConn.Execute strSQL
        Call subLoadGridSource
    End If
    Exit Sub
a:
    MsgBox "Maaf Data tidak bisa di Hapus", vbCritical, "error"
End Sub

Private Sub cmdSimpan_Click()
    If txtKdBarang.Text = "" Then
        MsgBox "Nama Barang Harus dipilih", vbInformation, "Informasi"
        txtNamaBrg.SetFocus
        Exit Sub
    End If
    If dcAsalBrg.Text = "" Then
        MsgBox "Asal Barang Harus diisi", vbInformation, "Informasi"
        dcAsalBrg.SetFocus
        Exit Sub
    End If
    If txtNamaBrg.Text = "" Then
        MsgBox "Nama Barang Harus diisi", vbInformation, "Informasi"
        txtNamaBrg.SetFocus
        Exit Sub
    End If
    If txtJmlMin.Text = "" Then
        MsgBox "Jumlah Minimal Harus diisi", vbInformation, "Informasi"
        txtJmlMin.SetFocus
        Exit Sub
    End If
    If txtJmlStok.Text = "" Then
        MsgBox "Jumlah Stok Harus diisi", vbInformation, "Informasi"
        txtJmlStok.SetFocus
        Exit Sub
    End If
    
    If sp_StockBarang("A") = False Then Exit Sub

    txtJmlMin = ""
    txtJmlStok = ""
    dcAsalBrg.Text = ""
    txtNamaBrg.Text = ""
    txtLokasi.Text = ""
    frameDataBrg.Visible = False
    txtNamaBrg.SetFocus
    Call subLoadGridSource
End Sub

Private Function sp_StockBarang(f_Status As String) As Boolean
    On Error GoTo errLoad

    sp_StockBarang = True
    Dim adoCommand As New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, txtKdBarang.Text)
        .Parameters.Append .CreateParameter("KdAsal", adChar, adParamInput, 2, dcAsalBrg.BoundText)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("JmlMin", adInteger, adParamInput, , CInt(txtJmlMin))
        .Parameters.Append .CreateParameter("JmlStok", adDouble, adParamInput, , CDec(txtJmlStok))
        .Parameters.Append .CreateParameter("Lokasi", adVarChar, adParamInput, 12, IIf(txtLokasi.Text = "", Null, txtLokasi.Text))
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, f_Status)

        .ActiveConnection = dbConn
        .CommandText = "dbo.AUD_StokRuangan"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("return_value").value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data", vbCritical, "Validasi"
            sp_StockBarang = False
        End If
    End With

    Exit Function
errLoad:
    Call msubPesanError
End Function

Private Sub cmdPesan_Click()
On Error GoTo errLoad

'If dgBrg.ApproxCount = 0 Then Exit Sub
If dgBrg.Rows <= 1 Then Exit Sub

    If bolStatusFIFO = True Then
        strNoTerima = dgBrg.TextMatrix(dgBrg.Row, 16)
    End If
    mstrKdBarang = txtKdBarang.Text
    mstrNamaBarang = txtNamaBrg.Text
    With frmPemesananBarang
        .Show
        
        If mstrKdInstalasiLogin = "07" And mstrKdRuangan <> "701" Then
            .dcRuanganTujuan.BoundText = "701"
        Else
        
            .dcRuanganTujuan.BoundText = ""
        End If
        
        .txtKdBarang = dgBrg.TextMatrix(dgBrg.Row, 1)
        
        .txtNamaBarang = dgBrg.TextMatrix(dgBrg.Row, 2)
        strSQL = "select  * " & _
                 " from V_CariBarangMedisFifo " & _
                 " where [Nama Barang] like '" & .txtNamaBarang.Text & "%' And KdRuangan='" & .dcRuanganTujuan.BoundText & "' " & _
                 " ORDER BY [Nama Barang]"
        Set dbRst = Nothing
        Call msubRecFO(dbRst, strSQL)
        
        If dbRst.EOF = False Then
        Dim jumlahStokOnHand As Long
        jumlahStokOnHand = 0
        If (bolStatusFIFO = True) Then
            strSQL = "select JmlStokOnHand from stokRuanganFIFO where kdBarang='" & dbRst("KdBarang").value & "' and kdRUangan='" & .dcRuanganTujuan.BoundText & "' and kdasal='" & dbRst("KdAsal").value & "' "
        ElseIf (bolStatusFIFO = False) Then
            strSQL = "select JmlStokOnHand from stokRuangan where kdBarang='" & dbRst("KdBarang").value & "' and kdRUangan='" & .dcRuanganTujuan.BoundText & "' and kdasal='" & dbRst("KdAsal").value & "'"
        End If
        
        
        Call msubRecFO(rs, strSQL)
        For i = 1 To rs.RecordCount
         jumlahStokOnHand = jumlahStokOnHand + rs("JmlStokOnHand").value
         rs.MoveNext
         Next i
            .txtStock.Text = jumlahStokOnHand 'dbRst.Fields("JmlStok")
            .dgObatAlkes.Visible = False
            .txtJumlah.SetFocus
        Else
            .txtNamaBarang.Text = ""
            .dgObatAlkes.Visible = False
            
            MsgBox "Barang tersebut tidak tersedia/ Silahkan pastikan ruangan tujuan", vbInformation, "Validasi": Exit Sub
'            .dcStatusBarang.Text = ""
'            .dcRuanganTujuan.Text = ""
            
            
        End If
    End With

'strSQL = "SELECT top 1 MasterBarang.KdBarang, MasterBarang.KdPabrik, StrukTerima.KdSupplier " & _
'         "FROM MasterBarang INNER JOIN DetailTerimaBarang ON " & _
'         "MasterBarang.KdBarang = DetailTerimaBarang.KdBarang INNER JOIN " & _
'         "StrukTerima ON DetailTerimaBarang.NoTerima = StrukTerima.NoTerima " & _
'         "WHERE (MasterBarang.KdBarang = '" & dgBrg.Columns(1).Value & "') And DetailTerimaBarang.kdAsal = '" & dgBrg.Columns("KdAsal").Value & "' order by StrukTerima.noterima desc"
'Call msubRecFO(rsC, strSQL)
'
'strSQL = "select  * " & _
'         " from V_CariBarangMedisfifo " & _
'         " where kdbarang = '" & dgBrg.Columns(1).Value & "' And KdRuangan='" & mstrKdRuangan & "' "
'Call msubRecFO(rsD, strSQL)
'If rsD.EOF = False Then
'    With frmPemesanankeSupplier
'        .Show
'        If rsC.EOF = False Then
'            .dcPabrik.BoundText = IIf(IsNull(rsC("kdPabrik").Value), "", rsC("kdPabrik").Value)
'            .dcSupplier.BoundText = IIf(IsNull(rsC("kdSupplier").Value), "", rsC("kdSupplier").Value)
'        Else
'            .dcPabrik.BoundText = ""
'            .dcSupplier.BoundText = ""
'        End If
'
'        .dcSumberDana.BoundText = dgBrg.Columns(10).Value
'        .fgData.TextMatrix(1, 0) = dgBrg.Columns(1).Value
'        .fgData.TextMatrix(1, 1) = dgBrg.Columns(2).Value
'        .fgData.TextMatrix(1, 2) = dgBrg.Columns(3).Value
'        If rsD.EOF = False Then
'        .fgData.TextMatrix(1, 3) = IIf(IsNull(rsD("Satuan").Value), "", rsD("Satuan").Value)
'        .fgData.TextMatrix(1, 6) = IIf(IsNull(rsD("Discount").Value), "", rsD("Discount").Value)
'        Else
'        .fgData.TextMatrix(1, 3) = ""
'        .fgData.TextMatrix(1, 6) = ""
'        End If
'        .fgData.TextMatrix(1, 4) = dgBrg.Columns(5).Value
'        .fgData.TextMatrix(1, 7) = dgBrg.Columns(10).Value
'    End With
Exit Sub
errLoad:
    Call msubPesanError
    'Resume 0
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dcAsalBrg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtJmlMin.SetFocus
    End If
End Sub

Private Sub dcRuangan_Change()
    Call subLoadGridSource
End Sub
Private Sub dgBarang_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgBarang
    WheelHook.WheelHook dgBarang
End Sub

Private Sub dgBarang_DblClick()
    Call dgBarang_KeyPress(13)
End Sub

Private Sub dgBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If intJmlBarang = 0 Then Exit Sub
        Dim strkd As String
        strkd = dgBarang.Columns(0).value
        txtNamaBrg.Text = dgBarang.Columns(1).value
        strkdbarang = strkd
        If strkdbarang = "" Then
            MsgBox "Pilih dulu Nama Barang yg ingin di proses", vbCritical, "Validasi"
            txtNamaBrg.Text = ""
            dgBarang.SetFocus
            Exit Sub
        End If
        frameDataBrg.Visible = False
    End If
    If KeyAscii = 27 Then
        frameDataBrg.Visible = False
    End If
End Sub

Private Sub dgBrg_Click()
'    WheelHook.WheelUnHook
'    Set MyProperty = dgBrg
'    WheelHook.WheelHook dgBrg
    With dgBrg
        If .Row = 0 Then Exit Sub
        txtKdBarang.Text = .TextMatrix(.Row, 1)
        txtNamaBrg.Text = .TextMatrix(.Row, 2)
        dcAsalBrg.BoundText = .TextMatrix(.Row, 9)
        txtJmlMin.Text = .TextMatrix(.Row, 4)
        txtJmlStok.Text = .TextMatrix(.Row, 5)
        txtLokasi.Text = .TextMatrix(.Row, 7)
    End With
    frameDataBrg.Visible = False

End Sub

Private Sub dgBrg_RowColChange()
On Error Resume Next
    lblJmlData.Caption = dgBrg.Row & " / " & dgBrg.Rows - 1 & " Data"
End Sub

'Private Sub dgBrg_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'    On Error Resume Next
'
'    With dgBrg
'        If .ApproxCount = 0 Then Exit Sub
'        txtKdBarang.Text = .Columns("KdBarang")
'        txtNamaBrg.Text = .Columns("Nama Barang")
'        dcAsalBrg.BoundText = .Columns("KdAsal")
'        txtJmlMin.Text = .Columns("JmlMinimum")
'        txtJmlStok.Text = .Columns("JmlStok")
'        txtLokasi.Text = .Columns("Lokasi")
'    End With
'    frameDataBrg.Visible = False
'
'    lblJmlData.Caption = dgBrg.Bookmark & " / " & dgBrg.ApproxCount & " Data"
'End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Or KeyAscii = Asc("[") Or KeyAscii = Asc("]") Then KeyAscii = 0
End Sub

Private Sub Form_Load()
    On Error GoTo errLoad
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)
    Set rs = Nothing
    rs.Open "select * from asalbarang where statusenabled<>0", dbConn, adOpenDynamic, adLockOptimistic
    Set dcAsalBrg.RowSource = rs
    dcAsalBrg.ListField = rs.Fields(1).Name
    dcAsalBrg.BoundColumn = rs.Fields(0).Name

'    If bolStatusFIFO = True Then
'        chkStokGlobal.Visible = True
'    Else
        chkStokGlobal.Visible = False
'    End If

    Set rs = Nothing
    
    Call msubDcSource(dcRuangan, rs, "select KdRuangan,NamaRuangan from Ruangan Where StatusEnabled='1'")
    Call subLoadGridSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub optSemua_Click()
    Call subLoadGridSource
End Sub

Private Sub optStokBawahMin_Click()
    Call subLoadGridSource
End Sub

Private Sub optStokMendekatiMin_Click()
    Call subLoadGridSource
End Sub

Private Sub txtCariAsalBarang_Change()
    On Error GoTo errLoad
'    Call subLoadGridSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtCariAsalBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call subLoadGridSource
End Sub

Private Sub txtCariBarang_Change()
    On Error GoTo errLoad
'    Call subLoadGridSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtCariBarang_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then Call subLoadGridSource
End Sub

Private Sub txtCariJenisBarang_Change()
    On Error GoTo errLoad
'    Call subLoadGridSource
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtCariJenisBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call subLoadGridSource
End Sub

Private Sub txtJmlMin_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        txtJmlStok.SetFocus
    End If
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub txtJmlStok_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then txtLokasi.SetFocus
    If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub txtLokasi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dgBarang.SetFocus
End Sub

Private Sub txtNamaBrg_Change()
    If tempbolTampil = True Then Exit Sub
    strFilter = "WHERE [nama barang] like '" & txtNamaBrg.Text & "%'"
    strkdbarang = ""
    frameDataBrg.Visible = True
End Sub

Sub subLoadGridSource()
    On Error GoTo errLoad
    Dim strJmlStok As Integer
    Dim strJmlMinimum As Integer
    
    
    strSQL = "Select Value from SettingGlobal where Prefix ='BatasMinimumStok'"
    Call msubRecFO(rsA, strSQL)
    If rsA.EOF = True Then
        strBatasMinimum = 0
    Else
        strBatasMinimum = rsA.Fields("Value")
    End If
    
    
     If bolStatusFIFO = True Then
        If optStokMendekatiMin.value = True Then
            If dcRuangan.Text = "" Then
'                strSQL = "SELECT * " & _
'                         " FROM V_AmbilStockBarangFIFO " & _
'                         " WHERE  (JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum) and ((JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum) >= JmlStok and JmlStok >= JmlMinimum " & _
'                         "and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
                
                'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
                strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                         " FROM V_AmbilStockBarangFIFO " & _
                         " WHERE  (JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum) and JmlStok >= JmlMinimum " & _
                         " and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
            Else
'                strSQL = "SELECT * " & _
'                         " FROM V_AmbilStockBarangFIFO " & _
'                         " WHERE  (JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum) and ((JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum) >= JmlStok and JmlStok >= JmlMinimum " & _
'                         " [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
                
                'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
                strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                         " FROM V_AmbilStockBarangFIFO " & _
                         " WHERE  (JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum) and JmlStok >= JmlMinimum " & _
                         " and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
            End If
        ElseIf optStokBawahMin.value = True Then
            If dcRuangan.Text = "" Then
'                strSQL = "SELECT * " & _
'                         " FROM V_AmbilStockBarangFIFO " & _
'                         " WHERE JmlMinimum > JmlStok and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
                
                'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
                strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                         " FROM V_AmbilStockBarangFIFO " & _
                         " WHERE JmlMinimum > JmlStok and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
            Else
'                strSQL = "SELECT * " & _
'                         " FROM V_AmbilStockBarangFIFO " & _
'                         " WHERE JmlMinimum > JmlStok and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
                
                'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
                strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                         " FROM V_AmbilStockBarangFIFO " & _
                         " WHERE JmlMinimum > JmlStok and [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
            End If
        Else
            If dcRuangan.Text = "" Then
'                strSQL = "SELECT * " & _
'                         " FROM V_AmbilStockBarangFIFO " & _
'                         " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
                
                'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
                strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                         " FROM V_AmbilStockBarangFIFO " & _
                         " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
            Else
'                strSQL = "SELECT * " & _
'                         " FROM V_AmbilStockBarangFIFO " & _
'                         " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
                
                'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
                strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                         " FROM V_AmbilStockBarangFIFO " & _
                         " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
            End If
        End If
    Else
        If dcRuangan.Text = "" Then
'            strSQL = "SELECT * " & _
'                     " FROM V_AmbilStockBarang " & _
'                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
            
            'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
             strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                     " FROM V_AmbilStockBarang " & _
                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & mstrKdRuangan & "' order by [Nama Barang]"
        Else
'            strSQL = "SELECT * " & _
'                     " FROM V_AmbilStockBarang " & _
'                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
            
            'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
            strSQL = "SELECT *,CASE WHEN JmlStok < JmlMinimum THEN 'MERAH' WHEN JmlStok <= (JmlMinimum * '" & strBatasMinimum & "' /100)+JmlMinimum THEN 'KUNING' ELSE 'PUTIH' END AS Warna " & _
                     " FROM V_AmbilStockBarang " & _
                     " WHERE [Nama Barang] LIKE '%" & txtCariBarang & "%' AND [Jenis Barang] LIKE '%" & txtCariJenisBarang & "%' AND [Asal Barang] LIKE '%" & txtCariAsalBarang & "%' AND KdRuangan = '" & dcRuangan.BoundText & "' order by [Nama Barang]"
        End If
    End If
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
'    Set dgBrg.DataSource = rs
'    strSQL = "Select Value from SettingGlobal where Prefix ='BatasMinimumStok'"
'    Call msubRecFO(rsa, strSQL)
'    If rsa.EOF = True Then
'        strBatasMinimum = 0
'    Else
'        strBatasMinimum = rsa.Fields("Value")
'    End If
    
    With dgBrg
        .Cols = 17
        .Rows = 1
        
        .MergeCells = flexMergeFree
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1200
        .ColWidth(2) = 3500
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1500

        .ColWidth(8) = 1200         'Kekuatan
        .ColWidth(9) = 0         'KdAsal
        .ColWidth(10) = 0        'KdDetailJenisBarang
        .ColWidth(11) = 0        'KdRuangan
        .ColWidth(12) = 0 'HargaNetto
        .ColWidth(13) = 0 'Discount
        .ColWidth(14) = 0 'KdSatuanJmlB
        .ColWidth(15) = 1100
        .ColWidth(16) = 0
        
        
        
        .TextMatrix(0, 0) = "Nama Ruangan"
        .TextMatrix(0, 1) = "Kode Barang"
        .TextMatrix(0, 2) = "Nama Barang"
        .TextMatrix(0, 3) = "Asal Barang"
        .TextMatrix(0, 4) = "Jml. Min"
        .TextMatrix(0, 5) = "Jml. Stok"
        .TextMatrix(0, 6) = "Satuan"
        .TextMatrix(0, 7) = "Lokasi"
        .TextMatrix(0, 8) = "Kekuatan"
        .TextMatrix(0, 9) = "KdAsal"
        .TextMatrix(0, 10) = "KdDetailJenisBarang"
        .TextMatrix(0, 11) = "KdRuangan"
        .TextMatrix(0, 12) = "HargaNetto"
        .TextMatrix(0, 13) = "Discount"
        .TextMatrix(0, 14) = "KdSatuanJmlB"
        .TextMatrix(0, 15) = "JmlMax"
        .TextMatrix(0, 16) = "NoTerima"
        
        If (rs.EOF = True) Then Exit Sub
        rs.MoveFirst
        
        .Redraw = False
        
         For i = 0 To rs.RecordCount - 1
            .Rows = i + 2
            
            
            .TextMatrix(i + 1, 0) = rs("NamaRuangan")
            .TextMatrix(i + 1, 1) = rs("KdBarang")
            .TextMatrix(i + 1, 2) = rs("Nama Barang")
            .TextMatrix(i + 1, 3) = rs("Asal Barang")
            .TextMatrix(i + 1, 4) = rs("JmlMinimum")
            .TextMatrix(i + 1, 5) = rs("JmlStok")
            .TextMatrix(i + 1, 6) = rs("Satuan")
            .TextMatrix(i + 1, 7) = IIf(IsNull(rs("Lokasi")) = True, "", rs("Lokasi"))
            .TextMatrix(i + 1, 8) = IIf(IsNull(rs("KeKuatan")) = True, "", rs("KeKuatan"))
            .TextMatrix(i + 1, 9) = IIf(IsNull(rs("KdAsal")) = True, "", rs("KdAsal"))
            .TextMatrix(i + 1, 10) = IIf(IsNull(rs("KdDetailJenisBarang")) = True, "", rs("KdDetailJenisBarang"))
            .TextMatrix(i + 1, 11) = IIf(IsNull(rs("KdRuangan")) = True, "", rs("KdRuangan"))
            .TextMatrix(i + 1, 12) = IIf(IsNull(rs("HargaNetto")) = True, "", rs("HargaNetto"))
            .TextMatrix(i + 1, 13) = IIf(IsNull(rs("Discount")) = True, "", rs("Discount"))
            .TextMatrix(i + 1, 14) = IIf(IsNull(rs("KdSatuanJmlK")) = True, "", rs("KdSatuanJmlK"))
            .TextMatrix(i + 1, 15) = IIf(IsNull(rs("JmlMax")) = True, "", rs("JmlMax"))
            .TextMatrix(i + 1, 16) = IIf(IsNull(rs("NoTerima")) = True, "", rs("NoTerima"))

'            strJumlahMinimum = (rs("JmlMinimum") * strBatasMinimum / 100) + rs("JmlMinimum")
'            Dim j As Integer
'            For j = 0 To .Cols - 1
'                If (j = 1 Or j = 2 Or j = 3 Or j = 4 Or j = 5 Or j = 6 Or j = 7 Or j = 8 Or j = 17 Or j = 15 Or j = 16) Then
'                    checkBool = True
'                    .Row = i + 1
'                    .Col = j
'                    If rs("JmlStok") <= strJumlahMinimum And strJumlahMinimum >= rs("JmlStok") And rs("JmlStok") >= (rs("JmlMinimum")) Then
'                        .CellBackColor = vbYellow
'                    ElseIf (rs("JmlMinimum") >= rs("JmlStok")) Then
'                        .CellBackColor = vbRed
'                    Else
'                        .CellBackColor = vbWhite
'                    End If
'                End If
'            Next j
            
            'Diganti karena untuk memberi warna di grid, diambil dari query 14082017 dadan
            Dim colLoop As Integer
            If rs("Warna") = "MERAH" Then
                For colLoop = 0 To .Cols - 1
                    .Row = i + 1
                    .Col = colLoop
                    .CellBackColor = vbRed
'                    .CellForeColor = vbWhite
                Next colLoop
            ElseIf rs("Warna") = "KUNING" Then
                For colLoop = 0 To .Cols - 1
                    .Row = i + 1
                    .Col = colLoop
                    .CellBackColor = vbYellow
                Next colLoop
            End If

            rs.MoveNext
         Next i
         
         .Redraw = True
         
        lblJmlData.Caption = 0 & " / " & .Rows - 1 & " Data"
        checkBool = False
    End With

'    With dgBrg
'        .Columns(0).Width = 0
'        .Columns(1).Width = 1200
'        .Columns(1).Alignment = dbgCenter
'        .Columns(2).Width = 4700
'        .Columns(3).Width = 1200
'        .Columns(4).Width = 800
'        .Columns(4).Alignment = dbgRight
'        .Columns(5).Width = 900
'        .Columns(5).Alignment = dbgRight
'        .Columns(6).Width = 2000
'        .Columns(7).Width = 0
'        .Columns(7).Alignment = dbgRight
'        .Columns(8).Width = 0           'Kekuatan
'        .Columns(9).Width = 0           'KdAsal
'        .Columns(10).Width = 0          'KdDetailJenisBarang
'        .Columns(11).Width = 0          'KdRuangan
'        .Columns(12).Width = 0 'HargaNetto
'        .Columns(13).Width = 0 'Discount
'        .Columns(14).Width = 0 'KdSatuanJmlB
'        .Columns(15).Width = 0
'        .Columns("NoTerima").Width = 0
'
'        lblJmlData.Caption = 0 & " / " & .ApproxCount & " Data"
'    End With
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtNamaBrg_KeyPress(KeyAscii As Integer)
    On Error GoTo hell
    If KeyAscii = 27 Then
        txtNamaBrg = ""
        txtJmlStok = ""
        txtJmlMin = ""
        dcAsalBrg.Text = ""
        frameDataBrg.Visible = False
    End If
    If KeyAscii = 13 Then
        dgBarang.SetFocus
    End If
    If KeyAscii = 39 Then KeyAscii = 0
hell:
End Sub

