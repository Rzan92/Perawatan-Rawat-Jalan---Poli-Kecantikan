VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmBayar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Pembayaran"
   ClientHeight    =   4185
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9180
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmBayar.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4185
   ScaleWidth      =   9180
   Begin VB.TextBox txtNoBKM 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtTglMasuk 
      Height          =   495
      Left            =   0
      TabIndex        =   11
      Text            =   "u/ simpan tgl masuk"
      Top             =   120
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   0
      TabIndex        =   25
      Top             =   2880
      Width           =   9135
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   430
         Left            =   7200
         TabIndex        =   10
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdSimpan 
         Caption         =   "&Simpan"
         Height          =   430
         Left            =   5400
         TabIndex        =   9
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdCetak 
         Caption         =   "&Cetak"
         Height          =   450
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Visible         =   0   'False
         Width           =   2175
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   0
      TabIndex        =   16
      Top             =   960
      Width           =   9135
      Begin VB.Frame fraPembayaran 
         Caption         =   "Pembayaran"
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
         Left            =   8880
         TabIndex        =   28
         Top             =   -360
         Visible         =   0   'False
         Width           =   5535
         Begin VB.OptionButton optJnsBayar 
            Caption         =   "Tindakan Medis"
            Height          =   375
            Index           =   0
            Left            =   1560
            TabIndex        =   13
            Top             =   240
            Width           =   1575
         End
         Begin VB.OptionButton optJnsBayar 
            Caption         =   "Obat Alkes"
            Height          =   375
            Index           =   1
            Left            =   3240
            TabIndex        =   14
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optJnsBayar 
            Caption         =   "Semua"
            Height          =   375
            Index           =   2
            Left            =   4440
            TabIndex        =   15
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
      End
      Begin VB.TextBox txtSisaTagihan 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7200
         TabIndex        =   4
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox txtKembalian 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7200
         MaxLength       =   15
         TabIndex        =   7
         Top             =   1320
         Width           =   1695
      End
      Begin VB.TextBox txtJmlUang 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5400
         MaxLength       =   15
         TabIndex        =   6
         Top             =   1320
         Width           =   1695
      End
      Begin VB.TextBox txtTotalBiaya 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   240
         TabIndex        =   0
         Top             =   480
         Width           =   1815
      End
      Begin VB.TextBox txtTAsuransi 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2160
         TabIndex        =   1
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtTRS 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3840
         TabIndex        =   2
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtPembebasan 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5520
         TabIndex        =   3
         Top             =   480
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker dtpTglBayar 
         Height          =   330
         Left            =   3360
         TabIndex        =   5
         Top             =   1320
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   121372675
         UpDown          =   -1  'True
         CurrentDate     =   38295
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Pembayaran"
         Height          =   210
         Left            =   3360
         TabIndex        =   27
         Top             =   1080
         Width           =   1365
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Sisa Tagihan"
         Height          =   210
         Left            =   7200
         TabIndex        =   26
         Top             =   240
         Width           =   1005
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Total Bayar :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   240
         TabIndex        =   24
         Top             =   900
         Width           =   1830
      End
      Begin VB.Label lblTotalTagihan 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Rp. 8.000.000.000"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   23
         Top             =   1305
         Width           =   2880
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Uang Kembalian"
         Height          =   210
         Left            =   7200
         TabIndex        =   22
         Top             =   1080
         Width           =   1290
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Jumlah Uang"
         Height          =   210
         Left            =   5400
         TabIndex        =   21
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Total Biaya Pelayanan"
         Height          =   210
         Left            =   240
         TabIndex        =   20
         Top             =   240
         Width           =   1755
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Beban Penjamin"
         Height          =   210
         Left            =   2160
         TabIndex        =   19
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Beban Rumah Sakit"
         Height          =   210
         Left            =   3840
         TabIndex        =   18
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Pembebasan"
         Height          =   210
         Left            =   5520
         TabIndex        =   17
         Top             =   240
         Width           =   1035
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   29
      Top             =   3810
      Width           =   9180
      _ExtentX        =   16193
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   8043
            Text            =   "Cetak Detail Kuitansi (F1)"
            TextSave        =   "Cetak Detail Kuitansi (F1)"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   8043
            Text            =   "Cetak Kuitansi (F9)"
            TextSave        =   "Cetak Kuitansi (F9)"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   30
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
      Picture         =   "frmBayar.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   7320
      Picture         =   "frmBayar.frx":368B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmBayar.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7455
   End
End
Attribute VB_Name = "frmBayar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim blnCmdSimpan As Boolean

Private Sub cmdCetak_Click()
    Dim Report As New crKuitansiHajiHalfA4
    Set Report = New crKuitansiHajiHalfA4

    strSQL = "SELECT * FROM V_JudulKasir " _
    & "WHERE (NoPendaftaran = '" & mstrNoPen & "')"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    With Report
        .txtNamaPasien.SetText rs.Fields("Nama Pasien").Value
        If rs("JK").Value = "W" Then
            .txtJnsKelamin.SetText "Wanita"
        Else
            .txtJnsKelamin.SetText "Pria"
        End If
        If Not IsNull(rs.Fields("Alamat").Value) Then .txtAlamatPasien.SetText rs.Fields("Alamat").Value
        .txtTglDaftar.SetText rs.Fields("TglMasuk").Value
        .txtSubIns.SetText rs.Fields("SubInstalasi").Value
        .txtDokter.SetText rs.Fields("Dokter").Value
        .txtJenisPasien.SetText rs.Fields("JenisPasien").Value
        .txtnocm.SetText rs.Fields("NoCM").Value
        Set dbcmd = New ADODB.Command
        Set dbcmd.ActiveConnection = dbConn

        dbcmd.CommandText = "sELECT * FROM V_RincianTotalBiayaPelayananNotNull " _
        & "WHERE (NoStruk = '" & mstrNoStruk & "') And (NoPendaftaran = '" & mstrNoPen & "')"
        dbcmd.CommandType = adCmdUnknown

        .Database.AddADOCommand dbConn, dbcmd
        .txtNamaRS.SetText strNNamaRS
        .txtalamat.SetText strNAlamatRS
        .txtAlamat2.SetText strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
        .txtnopendaftaran.SetText mstrNoPen

        .txtNoStruk.SetText mstrNoStruk
        .txtBayar.SetText lblTotalTagihan.Caption
        .txtPembebasan.SetText txtPembebasan.Text
        .txtPetugasKasir.SetText strNmPegawai
        .txtTanggunganRS.SetText txtTRS.Text
        .txtTanggungan.SetText txtTAsuransi.Text
        .txtSisaTagihan.SetText txtSisaTagihan.Text
        If CCur(txtJmlUang.Text) > CCur(lblTotalTagihan.Caption) Then
            .txtJmlDibayar.SetText FormatCurrency(CCur(lblTotalTagihan.Caption), 2)
        Else
            .txtJmlDibayar.SetText FormatCurrency(CCur(txtJmlUang.Text), 2)
        End If
        .txtTerbilang.SetText NumToText(CCur(lblTotalTagihan.Caption))
        .usjenispelayanan.SetUnboundFieldSource ("{ado.Jenis_Item}")
        .ucBiaya.SetUnboundFieldSource ("{ado.Harga_Item}")
        .udtanggal.SetUnboundFieldSource ("{ado.TglPelayanan}")
        .usLayanan.SetUnboundFieldSource ("{ado.Nama_Item}")
        .unqty.SetUnboundFieldSource ("{ado.Jml_Item}")
        .uskelas.SetUnboundFieldSource ("{ado.Kelas}")
        .usRuangan.SetUnboundFieldSource ("{ado.Ruangan}")
        .PrintOut False
    End With
End Sub

Private Sub cmdSimpan_Click()
    Dim intJmlKomponen As Integer
    Dim i As Integer
    Dim strBerkat As String
    Dim lcurHarga As Currency
    On Error GoTo errLoad
    If CCur(txtJmlUang.Text) < CCur(lblTotalTagihan.Caption) Then
        MsgBox "Jumlah yang dibayar tidak boleh kurang dari total tagihan", vbCritical, "Validasi"
        txtJmlUang.SetFocus
        Exit Sub
    End If

    Call msubRecFO(rs, "SELECT KdKelompokPasien FROM V_JenisPasienNPenjamin WHERE (NoPendaftaran = '" & mstrNoPen & "')")
    If rs.EOF = True Then mstrKdJenisPasien = "01" Else mstrKdJenisPasien = rs("KdKelompokPasien").Value

    If sp_AddStrukBuktiKasMasuk() = False Then Exit Sub
    Set dbcmd = Nothing
    Call sp_AddStruk(dbcmd)
    Call sp_UpdateStatusPasienMRS(dbcmd)

'    If frmTransaksiPasien.chkBayarKarcis.Value = 1 Then
'        strSQL = "SELECT dbo.BiayaPelayanan.KdPelayananRS FROM dbo.BiayaPelayanan INNER JOIN dbo.PlynAdmInstalasi ON dbo.BiayaPelayanan.KdPelayananRS = dbo.PlynAdmInstalasi.KdPelayananRS WHERE dbo.BiayaPelayanan.NoPendaftaran='" & frmTransaksiPasien.txtNoPendaftaran.Text & "' AND dbo.BiayaPelayanan.NoStruk IS NULL AND dbo.PlynAdmInstalasi.KdInstalasi='02'"
'        msubRecFO rs, strSQL
'        For i = 1 To rs.RecordCount
'            sp_UpdateBiayaPelayanan dbcmd, rs("KdPelayananRS").Value
'            rs.MoveNext
'        Next i
'    End If

    MsgBox "Pembayaran Tagihan Pasien Sukses", vbInformation, "Informasi"
    cmdSimpan.Enabled = False
    fraPembayaran.Enabled = False
    mcurPembebasan = 0
    blnCmdSimpan = True
    Exit Sub
errLoad:
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing
    msubPesanError
End Sub

Private Sub cmdTutup_Click()
    Unload Me
    blnCmdSimpan = False
    Set rs = Nothing
    strSQL = "SELECT * FROM HargaKomponen where KdKomponen='06' and Status='T'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount <> 0 Then
        strSQL = "delete from HargaKomponen where KdKomponen='06' and Status='T'"
        dbConn.Execute strSQL
    End If
End Sub

Private Sub dtpTglBayar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtJmlUang.SetFocus
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo errLoad
    Dim strShiftKey As String

    strShiftKey = (Shift + vbShiftMask)

    Select Case KeyCode
        Case vbKeyF1
            If cmdSimpan.Enabled = True Then Exit Sub
            Call subCetakDetailKuitansi
        Case vbKeyF9
            If cmdSimpan.Enabled = True Then Exit Sub
            Call subCetakKuitansi
    End Select
    Call PlayFlashMovie(Me)
    Exit Sub
errLoad:
End Sub

Private Sub Form_Load()
    Call centerForm(Me, MDIUtama)
    Call PlayFlashMovie(Me)

    mcurTM_ST = 0
    mcurOA_ST = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    frmTransaksiPasien.Enabled = True
    mstrNoStruk = ""
    frmTransaksiPasien.subLoadPelayananDidapat
    frmTransaksiPasien.subPemakaianObatAlkes
End Sub

Private Sub optJnsBayar_Click(Index As Integer)
    Select Case Index
        Case 0
            txtTotalBiaya.Text = FormatCurrency(mcurTM_TBP, 2)
            txtTAsuransi.Text = FormatCurrency(mcurTM_TP, 2)
            txtTRS.Text = FormatCurrency(mcurTM_TRS, 2)
            txtPembebasan.Text = FormatCurrency(mcurTM_Pemb, 2)
            txtSisaTagihan.Text = FormatCurrency(0, 2)
            lblTotalTagihan.Caption = FormatCurrency(mcurTM_HrsDibyr, 2)
            txtJmlUang.Text = FormatCurrency(mcurTM_HrsDibyr, 2)
        Case 1
            txtTotalBiaya.Text = FormatCurrency(mcurOA_TBP, 2)
            txtTAsuransi.Text = FormatCurrency(mcurOA_TP, 2)
            txtTRS.Text = FormatCurrency(mcurOA_TRS, 2)
            txtPembebasan.Text = FormatCurrency(mcurOA_Pemb, 2)
            txtSisaTagihan.Text = FormatCurrency(0, 2)
            lblTotalTagihan.Caption = FormatCurrency(mcurOA_HrsDibyr, 2)
            txtJmlUang.Text = FormatCurrency(mcurOA_HrsDibyr, 2)
        Case 2
            txtTotalBiaya.Text = FormatCurrency(mcurAll_TBP, 2)
            txtTAsuransi.Text = FormatCurrency(mcurAll_TP, 2)
            txtTRS.Text = FormatCurrency(mcurAll_TRS, 2)
            txtPembebasan.Text = FormatCurrency(mcurAll_Pemb, 2)
            txtSisaTagihan.Text = FormatCurrency(0, 2)
            lblTotalTagihan.Caption = FormatCurrency(mcurAll_HrsDibyr, 2)
            txtJmlUang.Text = FormatCurrency(mcurAll_HrsDibyr, 2)
    End Select
End Sub

Private Sub optJnsBayar_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then dtpTglBayar.SetFocus
End Sub

Private Sub txtJmlUang_Change()
    If txtJmlUang.Text = "" Or Val(txtJmlUang.Text) = 0 Then txtJmlUang.Text = 0
    txtJmlUang = Format(txtJmlUang, "###,##0")
    txtJmlUang.SelStart = Len(txtJmlUang.Text)
    If CCur(lblTotalTagihan.Caption) - CCur(txtJmlUang.Text) >= 0 Then
        txtSisaTagihan.Text = FormatCurrency(CCur(lblTotalTagihan.Caption) - CCur(txtJmlUang.Text), 2)
        txtKembalian.Text = FormatCurrency(0, 2)
    Else
        txtSisaTagihan.Text = FormatCurrency(0, 2)
        txtKembalian.Text = FormatCurrency(CCur(txtJmlUang.Text) - CCur(lblTotalTagihan.Caption), 2)
    End If
    If txtJmlUang.Text < CCur(lblTotalTagihan) Then
        cmdSimpan.Enabled = False
    Else
        cmdSimpan.Enabled = True
    End If
End Sub

Private Sub txtJmlUang_GotFocus()
    txtJmlUang.SelStart = 0
    txtJmlUang.SelLength = Len(txtJmlUang.Text)
End Sub

Private Sub txtJmlUang_KeyPress(KeyAscii As Integer)
    Call SetKeyPressToNumber(KeyAscii)
    If KeyAscii = 13 Then
        If cmdSimpan.Enabled = True Then
            cmdSimpan.SetFocus
        Else
            cmdTutup.SetFocus
        End If
    End If
End Sub

'Store procedure untuk mengupdate status oasien masuk rs
Private Sub sp_UpdateStatusPasienMRS(ByVal adoCommand As ADODB.Command)
    On Error GoTo errLoad
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , txtTglMasuk.Text)
        .Parameters.Append .CreateParameter("StatusPeriksa", adChar, adParamInput, 1, "Y") '@StatusPeriksa char(1) --Y=Sudah, T=Belum, S=Sedang, B=Batal

        .ActiveConnection = dbConn
        .CommandText = "dbo.Update_RegistrasiPasienMRS"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam update status pasien masuk rumah sakit", vbCritical, "Validasi"
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
errLoad:
    Call msubPesanError("sp_UpdateStatusPasienMRS")
End Sub

'Store procedure untuk mengisi struk billing pasien
Private Sub sp_AddStruk(ByVal adoCommand As ADODB.Command)
    On Error GoTo errLoad
    Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoBKM", adChar, adParamInput, 10, txtNoBKM.Text)
        .Parameters.Append .CreateParameter("OutputNoStruk", adChar, adParamOutput, 10, Null)
        .Parameters.Append .CreateParameter("TglStruk", adDate, adParamInput, , Format(dtpTglBayar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, mstrNoCM)
        .Parameters.Append .CreateParameter("KdKelompokPasien", adChar, adParamInput, 2, mstrKdJenisPasien)
        .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, IIf(mstrKdPenjamin = "", "2222222222", mstrKdPenjamin))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("TotalBiaya", adCurrency, adParamInput, , CCur(txtTotalBiaya.Text))
        .Parameters.Append .CreateParameter("JmlHutangPenjamin", adCurrency, adParamInput, , CCur(txtTAsuransi.Text))
        .Parameters.Append .CreateParameter("JmlTanggunganRS", adCurrency, adParamInput, , CCur(txtTRS.Text))
        .Parameters.Append .CreateParameter("JmlPembebasan", adCurrency, adParamInput, , CCur(txtPembebasan.Text))
        .Parameters.Append .CreateParameter("JmlHrsDibayar", adCurrency, adParamInput, , mcurOA_HrsDibyrNow + mcurTM_HrsDibyrNow)

        'Pembayaran Tagihan Pasien
        If CCur(txtJmlUang.Text) > CCur(lblTotalTagihan.Caption) Then
            .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , CCur(lblTotalTagihan.Caption))
        Else
            .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , CCur(txtJmlUang.Text))
        End If
        .Parameters.Append .CreateParameter("JmlDiscount", adCurrency, adParamInput, , 0)
        .Parameters.Append .CreateParameter("SisaTagihan", adCurrency, adParamInput, , CCur(txtSisaTagihan.Text))
'        If frmTransaksiPasien.chkBayarKarcis.Value = 1 Then
'            .Parameters.Append .CreateParameter("StatusBayar", adChar, adParamInput, 1, "0")
'        ElseIf frmTransaksiPasien.chkBayarKarcis.Value = 0 Then
'            .Parameters.Append .CreateParameter("StatusBayar", adChar, adParamInput, 1, "1")
'        End If

        'Pembayaran Tagihan utk Obat & Alkes
        .Parameters.Append .CreateParameter("TotalBiayaOA", adCurrency, adParamInput, , mcurOA_TBP)
        .Parameters.Append .CreateParameter("JmlBayarOA", adCurrency, adParamInput, , mcurOA_HrsDibyr)
        .Parameters.Append .CreateParameter("JmlHutangPenjaminOA", adCurrency, adParamInput, , mcurOA_TP)
        .Parameters.Append .CreateParameter("JmlTanggunganRSOA", adCurrency, adParamInput, , mcurOA_TRS)
        .Parameters.Append .CreateParameter("JmlPembebasanOA", adCurrency, adParamInput, , mcurOA_Pemb)
        .Parameters.Append .CreateParameter("JmlHrsDibayarOA", adCurrency, adParamInput, , mcurOA_HrsDibyrNow)
        .Parameters.Append .CreateParameter("JmlDiscountOA", adCurrency, adParamInput, , mcurOA_Discount)
        .Parameters.Append .CreateParameter("SisaTagihanOA", adCurrency, adParamInput, , mcurOA_ST)

        'Pembayaran Tagihan utk Tindakan Medis
        .Parameters.Append .CreateParameter("TotalBiayaTM", adCurrency, adParamInput, , mcurTM_TBP)
        .Parameters.Append .CreateParameter("JmlBayarTM", adCurrency, adParamInput, , mcurTM_HrsDibyr)
        .Parameters.Append .CreateParameter("JmlHutangPenjaminTM", adCurrency, adParamInput, , mcurTM_TP)
        .Parameters.Append .CreateParameter("JmlTanggunganRSTM", adCurrency, adParamInput, , mcurTM_TRS)
        .Parameters.Append .CreateParameter("JmlPembebasanTM", adCurrency, adParamInput, , mcurTM_Pemb)
        .Parameters.Append .CreateParameter("JmlHrsDibayarTM", adCurrency, adParamInput, , mcurTM_HrsDibyrNow)
        .Parameters.Append .CreateParameter("JmlDiscountTM", adCurrency, adParamInput, , mcurTM_Discount)
        .Parameters.Append .CreateParameter("SisaTagihanTM", adCurrency, adParamInput, , mcurTM_ST)
        If optJnsBayar(0).Value = True Then
            .Parameters.Append .CreateParameter("StatusPiutang", adChar, adParamInput, 2, "TM")
        ElseIf optJnsBayar(1).Value = True Then
            .Parameters.Append .CreateParameter("StatusPiutang", adChar, adParamInput, 2, "OA")
        ElseIf optJnsBayar(2).Value = True Then
            .Parameters.Append .CreateParameter("StatusPiutang", adChar, adParamInput, 2, "SA")
        End If
        If optJnsBayar(2).Enabled = True Then
            If optJnsBayar(2).Value = True Then
                .Parameters.Append .CreateParameter("StatusBayarSemua", adChar, adParamInput, 1, "Y")
            Else
                .Parameters.Append .CreateParameter("StatusBayarSemua", adChar, adParamInput, 1, "T")
            End If
        Else
            .Parameters.Append .CreateParameter("StatusBayarSemua", adChar, adParamInput, 1, "Y")
        End If

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_StrukPelayananPasien"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Struk Billing Pasien", vbCritical, "Validasi"
        Else
            If Not IsNull(.Parameters("OutputNoStruk").Value) Then mstrNoStruk = .Parameters("OutputNoStruk").Value
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
errLoad:
    Call msubPesanError("sp_AddStruk")
End Sub

'Store procedure untuk mengupdate nostruk di tabel BiayaPelayanan
Private Sub sp_UpdateBiayaPelayanan(ByVal adoCommand As ADODB.Command, strKdPelayananRS As String)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoStruk", adChar, adParamInput, 10, mstrNoStruk)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, mstrNoPen)
        .Parameters.Append .CreateParameter("KdPelayananRS", adChar, adParamInput, 6, strKdPelayananRS)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Update_BiayaPelayanan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Pengupdate-an tabel BiayaPelayanan", vbCritical, "Validasi"
        Else
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
End Sub

'Store procedure untuk mengisi struk billing pasien
Private Function sp_AddStrukBuktiKasMasuk() As Boolean
    On Error GoTo errLoad

    sp_AddStrukBuktiKasMasuk = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("TglBKM", adDate, adParamInput, , Format(dtpTglBayar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdCaraBayar", adChar, adParamInput, 2, "01")
        .Parameters.Append .CreateParameter("KdJenisKartu", adChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("NamaBank", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("NoKartu", adVarChar, adParamInput, 50, Null)
        .Parameters.Append .CreateParameter("AtasNama", adVarChar, adParamInput, 50, Null)
        If CCur(txtJmlUang.Text) > CCur(lblTotalTagihan.Caption) Then
            .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , CCur(lblTotalTagihan.Caption))
        Else
            .Parameters.Append .CreateParameter("JmlBayar", adCurrency, adParamInput, , CCur(txtJmlUang.Text))
        End If
        .Parameters.Append .CreateParameter("Administrasi", adCurrency, adParamInput, , 0)
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("OutputNoBKM", adChar, adParamOutput, 10, Null)

        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_StrukBuktiKasMasuk"
        .CommandType = adCmdStoredProc
        .Execute

        If .Parameters("RETURN_VALUE").Value <> 0 Then
            MsgBox "Ada Kesalahan dalam Penyimpanan Struk Billing Pasien", vbCritical, "Validasi"
            sp_AddStrukBuktiKasMasuk = False
        Else
            If Not IsNull(.Parameters("OutputNoBKM").Value) Then txtNoBKM = .Parameters("OutputNoBKM").Value
        End If
        Set dbcmd = Nothing
    End With

    Exit Function
errLoad:
    sp_AddStrukBuktiKasMasuk = False
    Call msubPesanError("sp_AddStrukBuktiKasMasuk")
End Function

Private Sub subCetakDetailKuitansi()
    On Error GoTo hell
    vLaporan = "Print"
    mstrNoBKM = txtNoBKM.Text
    frmCetak.CetakUlang
hell:
End Sub

Private Sub subCetakKuitansi()
    On Error GoTo hell
    vLaporan = "Print"
    mstrNoBKM = txtNoBKM.Text
    frmCetak.CetakUlangJenisKuitansi
hell:
End Sub

