VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmMappingPaketObatAlkesKeItemObatAlkes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Mapping Paket Obat Alkes Ke Item ObatAlkes"
   ClientHeight    =   9135
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14025
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMappingPaketObatAlkesKeItemObatAlkes.frx":0000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9135
   ScaleWidth      =   14025
   Begin VB.TextBox txtParameterCariBerdasarkanNamaPaket 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3000
      TabIndex        =   16
      Top             =   8640
      Width           =   4215
   End
   Begin VB.TextBox txtParameterCariBerdasarkanNamaBarang 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   120
      TabIndex        =   13
      Top             =   8640
      Width           =   2775
   End
   Begin VB.Frame fraSatuanB 
      Height          =   7335
      Left            =   0
      TabIndex        =   8
      Top             =   1080
      Width           =   13965
      Begin VB.TextBox txtkekuatan 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4800
         TabIndex        =   27
         Top             =   2040
         Width           =   2400
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   120
         TabIndex        =   22
         Top             =   120
         Width           =   8175
         Begin VB.TextBox txtjmlracikan 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   4680
            TabIndex        =   31
            Top             =   600
            Width           =   1080
         End
         Begin VB.CheckBox chkStatusracikan 
            Caption         =   "Status Aktif"
            Height          =   255
            Left            =   2760
            TabIndex        =   30
            Top             =   240
            Width           =   1815
         End
         Begin VB.CommandButton cmdSimpanPaket 
            Caption         =   "Simpan"
            Height          =   375
            Left            =   5880
            TabIndex        =   29
            Top             =   600
            Width           =   975
         End
         Begin VB.CommandButton cmdHapusPaket 
            Caption         =   "Hapus"
            Height          =   375
            Left            =   7080
            TabIndex        =   28
            Top             =   600
            Width           =   975
         End
         Begin VB.TextBox txtkdracikan 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   1440
            TabIndex        =   25
            Top             =   240
            Width           =   1080
         End
         Begin MSDataListLib.DataCombo dcNamaracikan 
            Height          =   330
            Left            =   1440
            TabIndex        =   23
            Top             =   600
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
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
            Caption         =   "Jumlah racikan"
            Height          =   375
            Left            =   4680
            TabIndex        =   32
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Kode Racikan"
            Height          =   210
            Index           =   6
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Nama Racikan"
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   24
            Top             =   600
            Width           =   1110
         End
      End
      Begin VB.TextBox txtjmltablet 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   1560
         TabIndex        =   20
         Top             =   2400
         Width           =   2160
      End
      Begin MSDataGridLib.DataGrid dgDaftarBarang 
         Height          =   4335
         Left            =   120
         TabIndex        =   14
         Top             =   3000
         Visible         =   0   'False
         Width           =   13560
         _ExtentX        =   23918
         _ExtentY        =   7646
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            Locked          =   -1  'True
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.TextBox txtjumlah 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4800
         TabIndex        =   4
         Top             =   2400
         Width           =   2400
      End
      Begin VB.TextBox txtJmlML 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   1560
         TabIndex        =   2
         Top             =   2040
         Width           =   2160
      End
      Begin VB.TextBox txtKodeBarang 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   1560
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1080
      End
      Begin VB.TextBox txtNamaBarang 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   1560
         TabIndex        =   1
         Top             =   1680
         Width           =   6480
      End
      Begin MSDataGridLib.DataGrid dgMappingPaketObatAlkesKeItemObatAlkes 
         Height          =   4335
         Left            =   120
         TabIndex        =   9
         Top             =   2880
         Width           =   13560
         _ExtentX        =   23918
         _ExtentY        =   7646
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            Locked          =   -1  'True
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Jumlah /Tablet"
         Height          =   210
         Index           =   7
         Left            =   240
         TabIndex        =   21
         Top             =   2400
         Width           =   1215
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Jumlah"
         Height          =   210
         Index           =   5
         Left            =   3840
         TabIndex        =   19
         Top             =   2400
         Width           =   555
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Kode Barang"
         Height          =   210
         Index           =   2
         Left            =   240
         TabIndex        =   15
         Top             =   1320
         Width           =   1035
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nama Barang"
         Height          =   210
         Index           =   0
         Left            =   240
         TabIndex        =   12
         Top             =   1680
         Width           =   1065
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Jumlah /Ml"
         Height          =   210
         Index           =   1
         Left            =   240
         TabIndex        =   11
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Kekuatan"
         Height          =   210
         Index           =   3
         Left            =   3840
         TabIndex        =   10
         Top             =   2040
         Width           =   765
      End
   End
   Begin VB.CommandButton cmdTutup 
      Caption         =   "Tutu&p"
      Height          =   375
      Left            =   12045
      TabIndex        =   7
      Top             =   8640
      Width           =   1575
   End
   Begin VB.CommandButton cmdSimpan 
      Caption         =   "&Simpan"
      Height          =   375
      Left            =   10470
      TabIndex        =   3
      Top             =   8640
      Width           =   1575
   End
   Begin VB.CommandButton cmdHapus 
      Caption         =   "&Hapus"
      Height          =   375
      Left            =   8895
      TabIndex        =   5
      Top             =   8640
      Width           =   1575
   End
   Begin VB.CommandButton cmdBatal 
      Caption         =   "&Batal"
      Height          =   375
      Left            =   7320
      TabIndex        =   6
      Top             =   8640
      Width           =   1575
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Nama Racikan"
      Height          =   210
      Index           =   4
      Left            =   3000
      TabIndex        =   18
      Top             =   8400
      Width           =   1110
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Nama Barang"
      Height          =   210
      Index           =   3
      Left            =   120
      TabIndex        =   17
      Top             =   8400
      Width           =   1065
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   18120
      Picture         =   "frmMappingPaketObatAlkesKeItemObatAlkes.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmMappingPaketObatAlkesKeItemObatAlkes.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmMappingPaketObatAlkesKeItemObatAlkes.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   16455
   End
End
Attribute VB_Name = "frmMappingPaketObatAlkesKeItemObatAlkes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strFilter As String
Dim boolMatikanEventChange As Boolean

Private Sub cmdbatal_Click()
    On Error GoTo errLoad

    subLoadData
    subClearData
    
    Exit Sub
errLoad:
End Sub

Private Sub cmdHapus_Click()
    On Error GoTo errDelete
    
    
    If Periksa("text", txtNamaBarang, "Nama Barang belum diisi") = False Then Exit Sub
    If Periksa("text", txtKodeBarang, "Kode Barang belum diisi") = False Then Exit Sub
    If Periksa("datacombo", dcNamaracikan, "Nama paket belum diisi") = False Then Exit Sub
    If Periksa("text", txtkekuatan, "Jumlah kekuatan belum diisi") = False Then Exit Sub
    If Periksa("text", txtjumlah, "Jumlah belum diisi") = False Then Exit Sub
    
    If MsgBox("Apakah anda yakin akan menghapus data ini?", vbQuestion + vbYesNo, "Konfirmasi") = vbNo Then Exit Sub
    If sp_ItemRacikan("D") = False Then Exit Sub
   
    MsgBox "Penghapusan data berhasil", vbInformation, "Informasi"
    subClearData
    subLoadData

errDelete:
End Sub

Private Sub cmdHapusPaket_Click()
On Error GoTo duaDuaLima
    If MsgBox("Yakin Akan Menghapus Master Racikan dan seluruh isinya?", vbOKCancel, "validasi") = vbOK Then
        If sp_masterracikan("D") = False Then Exit Sub
    End If
'    If dcNamaracikan.Text = "" Then Exit Sub
'
'    strSQL = "Select NamaPaket From PaketObatAlkes Where NamaPaket='" & dcNamaracikan.Text & "'"
'    Call msubRecFO(rs, strSQL)
'    If rs.RecordCount < 1 Then
'        MsgBox "Paket tidak ada", vbCritical
'        Exit Sub
'    Else
'        strSQL = "Select NamaPaket From V_ItemPaketObatAlkes Where NamaPaket='" & dcNamaracikan.Text & "'"
'        Call msubRecFO(rs, strSQL)
'        If rs.RecordCount > 0 Then
'            MsgBox "Paket tidak boleh di delete, karena sudah dimappingkan", vbCritical
'            Exit Sub
'        Else
'
'            strSQL = "Delete PaketObatAlkes Where NamaPaket='" & dcNamaracikan.Text & "'"
'            Call msubRecFO(rs, strSQL)
'            Call msubDcSource(dcNamaPaket, rs, "SELECT distinct KdPaket, NamaPaket FROM PaketObatAlkes Order By NamaPaket")
'
'            dcNamaPaket.Text = ""
            MsgBox "Master racikan berhasil dihapus", vbInformation
'
'        End If
'
'    End If
    
Exit Sub

duaDuaLima:
    Call msubPesanError
End Sub

Private Sub cmdSimpanPaket_Click()
On Error GoTo duaDuaLima

    If dcNamaracikan.Text = "" Then Exit Sub
    
'    strSQL = "Select namaracikan From masterracikan Where Namaracikan='" & dcNamaracikan.Text & "'"
'    Call msubRecFO(rs, strSQL)
'    If rs.RecordCount > 0 Then
'        MsgBox "Nama racikan sudah ada", vbCritical
'        Exit Sub
'    Else
        
        If sp_masterracikan("A") = False Then Exit Sub
        MsgBox "Simpan master racikan berhasil", vbInformation
         subLoadData
        Call msubDcSource(dcNamaracikan, rs, "SELECT distinct kdracikan, Namaracikan FROM masterracikan Order By namaracikan")

'    End If
    
Exit Sub

duaDuaLima:
'    Resume 0
    Call msubPesanError
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub CmdSimpan_Click()
    On Error GoTo errSave
    If Periksa("text", txtNamaBarang, "Nama Barang belum diisi") = False Then Exit Sub
    If Periksa("text", txtKodeBarang, "Kode Barang belum diisi") = False Then Exit Sub
    If Periksa("datacombo", dcNamaracikan, "Nama paket belum diisi") = False Then Exit Sub
    If Periksa("text", txtkekuatan, "Jumlah kekuatan belum diisi") = False Then Exit Sub
    If Periksa("text", txtjumlah, "Jumlah belum diisi") = False Then Exit Sub
    
    If sp_ItemRacikan("A") = False Then Exit Sub
   
    MsgBox "Data berhasil disimpan", vbInformation, "Informasi"
    
    
    Call cmdbatal_Click
    subLoadData

errSave:
End Sub

Private Sub dcAsalBarang_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        dcNamaPaket.SetFocus
'    End If
End Sub



Private Sub dcNamaracikan_Change()
txtkdracikan.Text = dcNamaracikan.BoundText
StrSQL12 = "select * from v_mappingracikan where kdracikan='" & txtkdracikan.Text & "'"
Call msubRecFO(rs1, StrSQL12)
If rs1.EOF = False Then
    txtjmlracikan.Text = rs1("jumlahobatracikan").Value
    chkStatusracikan.Value = rs1("statusaktif").Value
Else
    txtkdracikan.Text = ""
    txtjmlracikan.Text = ""
End If
End Sub

Private Sub dgDaftarBarang_Click()
    WheelHook.WheelUnHook
    Set MyProperty = dgDaftarBarang
    WheelHook.WheelHook dgDaftarBarang
End Sub

Private Sub dgDaftarBarang_DblClick()
    boolMatikanEventChange = True
    txtNamaBarang.Text = dgDaftarBarang.Columns("NamaBarang")
    
    
    txtKodeBarang.Text = dgDaftarBarang.Columns("KdBarang")
'    dcAsalBarang.BoundText = dgDaftarBarang.Columns("KdAsal")
'    dcAsalBarang.Text = dgDaftarBarang.Columns("AsalBarang")
    dcNamaracikan.SetFocus
    
'    dcAsalBarang.SetFocus
    dgDaftarBarang.Visible = False
End Sub



Private Sub dgDaftarBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dgDaftarBarang_DblClick
    End If
End Sub

Private Sub dgMappingPaketObatAlkesKeItemObatAlkes_Click()
    On Error GoTo errLoad
    
    If dgMappingPaketObatAlkesKeItemObatAlkes.ApproxCount = 0 Then
        Exit Sub
    Else
        txtkdracikan.Text = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("kdracikan")
        dcNamaracikan.Text = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("namaracikan")
        dcNamaracikan.BoundText = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("kdracikan")
        txtKodeBarang.Text = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("KdBarang")
        txtjmlracikan.Text = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("jumlahobatracikan")
        txtKodeBarang.Text = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("kdbarang")
        txtNamaBarang.Text = dgMappingPaketObatAlkesKeItemObatAlkes.Columns("NamaBarang")
        txtJmlML.Text = msubKonversiKomaTitik(dgMappingPaketObatAlkesKeItemObatAlkes.Columns("mg"))
        txtjmltablet.Text = msubKonversiKomaTitik(dgMappingPaketObatAlkesKeItemObatAlkes.Columns("tablet"))
        txtkekuatan.Text = msubKonversiKomaTitik(dgMappingPaketObatAlkesKeItemObatAlkes.Columns("kekuatan"))
        txtjumlah.Text = msubKonversiKomaTitik(dgMappingPaketObatAlkesKeItemObatAlkes.Columns("jumlah"))
        'txtjmltablet.Text = msubKonversiKomaTitik(dgMappingPaketObatAlkesKeItemObatAlkes.Columns("tablet"))
        chkStatusracikan.Value = 1
    End If
    
    WheelHook.WheelUnHook
    Set MyProperty = dgMappingPaketObatAlkesKeItemObatAlkes
    WheelHook.WheelHook dgMappingPaketObatAlkesKeItemObatAlkes
    dgDaftarBarang.Visible = False
errLoad:

'    Call msubPesanError
End Sub

Private Sub dgMappingPaketObatAlkesKeItemObatAlkes_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error GoTo errLoad
    dgMappingPaketObatAlkesKeItemObatAlkes_Click
    Exit Sub
errLoad:
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then
        If dgDaftarBarang.Visible = True Then
            dgDaftarBarang.Visible = False
        End If
    End If
End Sub

Private Sub Form_Load()
'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    boolMatikanEventChange = False
    
    subLoadData
'    Call msubDcSource(dcAsalBarang, rs, "SELECT KdAsal, NamaAsal FROM AsalBarang where StatusEnabled=1 ORDER BY NamaAsal")
    Call msubDcSource(dcNamaracikan, rs, "SELECT distinct kdracikan, Namaracikan FROM masterracikan Order By namaracikan")
    With dgDaftarBarang
        .Top = txtNamaBarang.Top + txtNamaBarang.Height
        .Left = txtNamaBarang.Left
    End With
End Sub

'Untuk membersihkan data
Private Sub subClearData()
        
    txtJmlML.Text = ""
    txtKodeBarang.Text = ""
    
    boolMatikanEventChange = True
    txtNamaBarang.Text = ""
         
    txtjmltablet.Text = ""
    txtKodeBarang.Text = ""
    txtjumlah.Text = ""
    
    txtParameterCariBerdasarkanNamaBarang.Text = ""
    
'    chkStatusKolomTablet.Value = 0
    
    txtkekuatan.Text = ""
End Sub

'Untuk meload data
Private Sub subLoadData()
    On Error GoTo errLoad
    
    If txtParameterCariBerdasarkanNamaBarang.Text <> "" Then
        strFilter = " Where namaracikan Like '%" & txtParameterCariBerdasarkanNamaBarang.Text & "%'"
    End If
    
    If txtParameterCariBerdasarkanNamaBarang.Text = "" Then
        strFilter = " Where namabarang Like '%" & txtParameterCariBerdasarkanNamaPaket.Text & "%'"
    Else
        strFilter = strFilter & " And namaracikan Like '%" & txtParameterCariBerdasarkanNamaPaket.Text & "%'"
    End If
    
    strSQL = "Select * FROM v_mappingracikan " & strFilter
    msubRecFO rs, strSQL
    Set dgMappingPaketObatAlkesKeItemObatAlkes.DataSource = rs
    With dgMappingPaketObatAlkesKeItemObatAlkes
        .Columns("NamaBarang").Width = 3000
        .Columns("namaracikan").Width = 3000
    End With
    
    strFilter = ""
    
    Exit Sub
errLoad:
    msubPesanError
End Sub


Private Function sp_ItemRacikan(f_Status As String) As Boolean
    On Error GoTo errsp_ItemPaketObatAlkes
    sp_ItemRacikan = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("kdracikan", adVarChar, adParamInput, 5, txtkdracikan.Text)
        .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, txtKodeBarang.Text)
        .Parameters.Append .CreateParameter("jmlMl", adInteger, adParamInput, , IIf(txtJmlML.Text = "", 1, Val(txtJmlML.Text)))
        .Parameters.Append .CreateParameter("jmltablet", adInteger, adParamInput, , IIf(txtjmltablet.Text = "", 1, Val(txtjmltablet.Text)))
        .Parameters.Append .CreateParameter("jmlkekuatan", adInteger, adParamInput, , IIf(txtkekuatan.Text = "", 1, Val(txtkekuatan.Text)))
        .Parameters.Append .CreateParameter("jumlah", adInteger, adParamInput, , IIf(txtjumlah.Text = "", 1, Val(txtjumlah.Text)))
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, f_Status)

        .ActiveConnection = dbConn
        .CommandText = "AUD_ItemPaketracikan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data harga barang dari supplier", vbCritical, "Validasi"
            sp_ItemRacikan = False
        Else
            Call Add_HistoryLoginActivity("AUD_ItemPaketracikan")
        End If
    End With

    Exit Function
errsp_ItemPaketObatAlkes:
    sp_ItemRacikan = False
    msubPesanError
'    Resume 0
End Function


Private Function sp_masterracikan(f_Status As String) As Boolean
    On Error GoTo errsp_ItemPaketObatAlkes
    sp_masterracikan = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("kdracikan", adVarChar, adParamInput, 4, txtkdracikan.Text)
        .Parameters.Append .CreateParameter("namaracikan", adVarChar, adParamInput, 50, dcNamaracikan.Text)
        .Parameters.Append .CreateParameter("iduser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("jumlahobatracikan", adDouble, adParamInput, , IIf(txtjmlracikan.Text = "", 1, Val(txtjmlracikan.Text)))
        .Parameters.Append .CreateParameter("OutputKdRacikan", adInteger, adParamOutput, , Null)
        .Parameters.Append .CreateParameter("Statusaktif", adChar, adParamInput, 1, chkStatusracikan.Value)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, f_Status)

        .ActiveConnection = dbConn
        .CommandText = "AUD_Masterracikan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data harga barang dari supplier", vbCritical, "Validasi"
            sp_masterracikan = False
            txtkdracikan.Text = .Parameters("OutputKdRacikan").Value
        Else
            Call Add_HistoryLoginActivity("AUD_ItemPaketObatAlkes")
        End If
    End With

    Exit Function
errsp_ItemPaketObatAlkes:
    sp_masterracikan = False
    msubPesanError
'    Resume 0
End Function


Private Sub txtJmlBarang_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        cmdSimpan.SetFocus
    End If
End Sub

Private Sub txtDiskon_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        cmdSimpan.SetFocus
    End If
End Sub

Private Sub txtJmlML_LostFocus()
If txtJmlML.Text <> 0 Then
    txtjmltablet.Text = 0
End If
txtjumlah.Text = Val(txtJmlML.Text) * Val(txtjmlracikan.Text) / IIf(txtkekuatan.Text = "", 1, Val(txtkekuatan.Text))
End Sub

Private Sub txtjmltablet_LostFocus()
If txtjmltablet.Text <> 0 Then
    txtJmlML.Text = 0
End If
txtjumlah.Text = Val(txtjmltablet.Text) * Val(txtjmlracikan.Text) / IIf(txtkekuatan.Text = "", 1, Val(txtkekuatan.Text))

End Sub

Private Sub txtkekuatan_LostFocus()

txtjumlah.Text = (Val(txtjmltablet.Text) + Val(txtJmlML.Text)) * Val(txtjmlracikan.Text) / IIf(txtkekuatan.Text = "", 1, Val(txtkekuatan.Text))

End Sub

Private Sub txtNamaBarang_Change()
    Dim i As Integer
    Dim strLokalKdRuangan
    
    If boolMatikanEventChange = False Then
        dgDaftarBarang.Visible = True
        strSQL = "Select Value From SettingGlobal Where Prefix='KdRuanganFarmasi'"
        Call msubRecFO(rs, strSQL)
        If rs.RecordCount < 1 Then
            strLokalKdRuangan = "701"
        Else
            strLokalKdRuangan = rs("Value")
        End If
        
        strSQL = "SELECT * FROM V_AmbilDataBarang WHERE (NamaBarang LIKE '%" & txtNamaBarang.Text & "%') ORDER BY NamaBarang"
        
        msubRecFO rs, strSQL
        Set dgDaftarBarang.DataSource = rs
        With dgDaftarBarang
            .Columns("KdBarang").Width = 1500
            .Columns("NamaBarang").Width = 7000
        
        
        For i = 0 To .Columns.Count - 1
            .Columns(i).Width = 0
        Next i

        .Columns("KdBarang").Width = 0
        .Columns("NamaBarang").Width = 6000
'        .Columns("Jenis Barang").Width = 1500
        .Columns("Kekuatan").Width = 1000
'        .Columns("AsalBarang").Width = 1000
        .Columns("SatuanJmlK").Width = 1000
                                
        End With
                                
    Else
        boolMatikanEventChange = False
    End If
    
    
End Sub

Private Sub txtNamaBarang_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgDaftarBarang.Visible = True Then
            dgDaftarBarang.SetFocus
        End If
    End If
End Sub

Private Sub txtParameterCariBerdasarkanNamaBarang_Change()
    subLoadData
End Sub

Private Sub txtParameterCariBerdasarkanNamaPaket_Change()
    subLoadData
End Sub
