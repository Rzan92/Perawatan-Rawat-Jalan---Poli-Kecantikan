VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmRegistrasiIBS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Registrasi Bedah Sentral "
   ClientHeight    =   5550
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9750
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmRegistrasiIBS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5550
   ScaleWidth      =   9750
   Begin VB.Frame Frame3 
      BackColor       =   &H80000004&
      Height          =   855
      Left            =   0
      TabIndex        =   34
      Top             =   4680
      Width           =   9735
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   450
         Left            =   8040
         TabIndex        =   8
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdSimpan 
         Caption         =   "&Simpan"
         Height          =   450
         Left            =   6480
         TabIndex        =   6
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdLanjutkan 
         Caption         =   "&Lanjutkan"
         Height          =   450
         Left            =   6480
         TabIndex        =   7
         Top             =   240
         Visible         =   0   'False
         Width           =   1455
      End
   End
   Begin VB.Frame fraRegistrasi 
      Caption         =   "Data Registrasi"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   0
      TabIndex        =   25
      Top             =   2160
      Width           =   9735
      Begin VB.TextBox txtNoLab 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   6480
         TabIndex        =   26
         Top             =   2040
         Width           =   2055
      End
      Begin MSComCtl2.DTPicker dtpTglDiRujuk 
         Height          =   330
         Left            =   240
         TabIndex        =   3
         Top             =   1320
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   154599427
         UpDown          =   -1  'True
         CurrentDate     =   38072
      End
      Begin MSDataListLib.DataCombo dcRujukanAsal 
         Height          =   330
         Left            =   240
         TabIndex        =   0
         Top             =   600
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   582
         _Version        =   393216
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
      Begin MSDataListLib.DataCombo dcTempatPerujuk 
         Height          =   330
         Left            =   2640
         TabIndex        =   1
         Top             =   600
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         Appearance      =   0
         BackColor       =   -2147483648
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
      Begin MSDataListLib.DataCombo dcNamaPerujuk 
         Height          =   330
         Left            =   5640
         TabIndex        =   2
         Top             =   600
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   582
         _Version        =   393216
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
      Begin MSComCtl2.DTPicker dtpTglDaftar 
         Height          =   330
         Left            =   2280
         TabIndex        =   4
         Top             =   1320
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   155189251
         UpDown          =   -1  'True
         CurrentDate     =   38072
      End
      Begin MSDataListLib.DataCombo dcJenisOperasi 
         Height          =   330
         Left            =   6480
         TabIndex        =   5
         Top             =   1320
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   582
         _Version        =   393216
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
      Begin MSComCtl2.DTPicker dtpTglRencana 
         Height          =   330
         Left            =   4320
         TabIndex        =   35
         Top             =   1320
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   155189251
         UpDown          =   -1  'True
         CurrentDate     =   38072
      End
      Begin MSDataListLib.DataCombo dcNoKamar 
         Height          =   330
         Left            =   240
         TabIndex        =   37
         Top             =   2040
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   582
         _Version        =   393216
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
      Begin MSDataListLib.DataCombo dcNoBed 
         Height          =   330
         Left            =   2040
         TabIndex        =   39
         Top             =   2040
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   582
         _Version        =   393216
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
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "No Bed"
         Height          =   210
         Left            =   2040
         TabIndex        =   40
         Top             =   1800
         Width           =   600
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "NoKamar"
         Height          =   210
         Left            =   240
         TabIndex        =   38
         Top             =   1800
         Width           =   720
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Rencana Operasi"
         Height          =   210
         Left            =   4320
         TabIndex        =   36
         Top             =   1080
         Width           =   1725
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Rujukan Asal"
         Height          =   210
         Index           =   1
         Left            =   240
         TabIndex        =   33
         Top             =   360
         Width           =   1020
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Nama Tempat Perujuk"
         Height          =   210
         Left            =   2640
         TabIndex        =   32
         Top             =   360
         Width           =   1830
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Dokter Perujuk"
         Height          =   210
         Left            =   5640
         TabIndex        =   31
         Top             =   360
         Width           =   1230
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Dirujuk"
         Height          =   210
         Left            =   240
         TabIndex        =   30
         Top             =   1080
         Width           =   930
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Sub Instansi / SMF"
         Height          =   210
         Left            =   6480
         TabIndex        =   29
         Top             =   1080
         Width           =   1515
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "No. IBS"
         Height          =   210
         Left            =   6480
         TabIndex        =   28
         Top             =   1785
         Width           =   615
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Tgl. Pendaftaran"
         Height          =   210
         Left            =   2280
         TabIndex        =   27
         Top             =   1080
         Width           =   1365
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Data Pasien"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   0
      TabIndex        =   9
      Top             =   960
      Width           =   9735
      Begin VB.TextBox txtNoCM 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   1800
         MaxLength       =   12
         TabIndex        =   20
         Top             =   480
         Width           =   1815
      End
      Begin VB.TextBox txtNamaPasien 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   3720
         MaxLength       =   50
         TabIndex        =   19
         Top             =   480
         Width           =   2655
      End
      Begin VB.TextBox txtJK 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   6480
         MaxLength       =   6
         TabIndex        =   18
         Top             =   480
         Width           =   375
      End
      Begin VB.Frame Frame4 
         Caption         =   "Umur"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   6960
         TabIndex        =   11
         Top             =   220
         Width           =   2535
         Begin VB.TextBox txtThn 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   120
            MaxLength       =   6
            TabIndex        =   14
            Top             =   250
            Width           =   375
         End
         Begin VB.TextBox txtBln 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   960
            MaxLength       =   6
            TabIndex        =   13
            Top             =   250
            Width           =   375
         End
         Begin VB.TextBox txtHr 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   12
            Top             =   250
            Width           =   375
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "thn"
            Height          =   210
            Left            =   600
            TabIndex        =   17
            Top             =   300
            Width           =   285
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "bln"
            Height          =   210
            Left            =   1440
            TabIndex        =   16
            Top             =   300
            Width           =   240
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "hr"
            Height          =   210
            Left            =   2280
            TabIndex        =   15
            Top             =   300
            Width           =   165
         End
      End
      Begin VB.TextBox txtNoPendaftaran 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   240
         MaxLength       =   10
         TabIndex        =   10
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "No. CM"
         Height          =   210
         Left            =   1800
         TabIndex        =   24
         Top             =   240
         Width           =   585
      End
      Begin VB.Label lblNamaPasien 
         AutoSize        =   -1  'True
         Caption         =   "Nama Pasien"
         Height          =   210
         Left            =   3720
         TabIndex        =   23
         Top             =   240
         Width           =   1020
      End
      Begin VB.Label lblJnsKlm 
         AutoSize        =   -1  'True
         Caption         =   "JK"
         Height          =   210
         Left            =   6600
         TabIndex        =   22
         Top             =   240
         Width           =   180
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "No. Pendaftaran"
         Height          =   210
         Left            =   240
         TabIndex        =   21
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   7920
      Picture         =   "frmRegistrasiIBS.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmRegistrasiIBS.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmRegistrasiIBS.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9495
   End
End
Attribute VB_Name = "frmRegistrasiIBS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strKdKelompokPasien As String
Dim rsS As New ADODB.recordset

Private Sub CmdSimpan_Click()
    If funcCekValidasi = False Then Exit Sub
    On Error GoTo errSimpan
    mstrNoPen = txtNoPendaftaran.Text
    strSQL = " SELECT dbo.KelompokPasien.KdKelompokPasien" & _
             " FROM dbo.PasienDaftar INNER JOIN" & _
             " dbo.KelompokPasien ON dbo.PasienDaftar.KdKelompokPasien = dbo.KelompokPasien.KdKelompokPasien" & _
             " WHERE (dbo.PasienDaftar.NoPendaftaran = '" & mstrNoPen & "')"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    
    strKdKelompokPasien = rs("KdKelompokPasien").Value
    
    Call sp_RegistrasiBS(dbcmd)
    
'    strSQL = "Update JadwalOperasi set TglRencanaOperasi='" & Format(dtpTglRencana, "yyyy/MM/dd HH:mm:00") & "' where NoIBS='" & txtNoLab.Text & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
'    Call msubRecFO(rs, strSQL)
'    If sp_ProgramOperasi = False Then Exit Sub
    
    strSQL = "Update JadwalOperasi set TglRencanaOperasi='" & Format(dtpTglRencana, "yyyy/MM/dd HH:mm:00") & "' where NoIBS='" & txtNoLab.Text & "' and NoPendaftaran='" & txtNoPendaftaran.Text & "'"
    Call msubRecFO(rs, strSQL)

    'Call frmCariPasienRujukan.cmdCari_Click
    mstrNoCM = txtNoCM.Text
    fraRegistrasi.Enabled = False
    cmdSimpan.Enabled = False
    'cmdLanjutkan.SetFocus
    blnRegistrasiIBS = True
    Exit Sub
errSimpan:
    Call msubPesanError
End Sub


Private Function sp_ProgramOperasi()
On Error GoTo errLoad

    sp_ProgramOperasi = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("KdProgram", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("KdRuanganAsal", adChar, adParamInput, 3, IIf(mstrKdRuanganPasien = "", "000", mstrKdRuanganPasien))
        .Parameters.Append .CreateParameter("KdRuangan", adVarChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("Diagnosa", adVarChar, adParamInput, 50, Null)
        .Parameters.Append .CreateParameter("Tindakan", adVarChar, adParamInput, 30, Null)
        .Parameters.Append .CreateParameter("TglRencana", adDate, adParamInput, , Format(dtpTglRencana.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("TglMulai", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("TglSelesai", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("KdKamar", adChar, adParamInput, 3, Null)
        .Parameters.Append .CreateParameter("Ket", adVarChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 3, "B")
        .Parameters.Append .CreateParameter("IdDokterAnastesi", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("Assisten", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("Ins", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("OL", adVarChar, adParamInput, 100, Null)
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 500, Null)
        .Parameters.Append .CreateParameter("OutputNoOrder", adChar, adParamOutput, 10, Null)
    
        .ActiveConnection = dbConn
        .CommandText = "dbo.AU_ProgramOperasi"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data", vbCritical, "Validasi"
            sp_ProgramOperasi = False
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing

    End With

Exit Function
errLoad:
    Call msubPesanError
End Function

Private Sub cmdTutup_Click()
    If cmdSimpan.Enabled = True Then
        If MsgBox("Simpan data registrasi", vbQuestion + vbYesNo, "Konfirmasi") = vbYes Then
            Call CmdSimpan_Click
            Exit Sub
        End If
    End If
    Unload Me
End Sub

Private Sub dcJenisOperasi_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then dcNoKamar.SetFocus

End Sub

Private Sub dcNoBed_GotFocus()
   On Error GoTo errLoad
    Dim tempKode As String

    strSQL = "SELECT NoBed,NoBed AS alias FROM dbo.StatusBed WHERE (dbo.StatusBed.StatusBed = 'K') AND (KdKamar = '" & dcNoKamar.BoundText & "')"
    Call msubDcSource(dcNoBed, rs, strSQL)


    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub dcNoBed_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdSimpan.SetFocus
End Sub

Private Sub dcNoKamar_Change()
    dcNoBed.Text = ""
End Sub

Private Sub dcNoKamar_GotFocus()
    strSQL = "SELECT KdKamar,NamaKamar FROM dbo.NoKamar WHERE KdRuangan='" & strRuanganPerujuk & "' AND KdKelas='" & mstrKdKelas & "'"
    Call msubDcSource(dcNoKamar, rsC, strSQL)
End Sub

Private Sub dcNoKamar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dcNoBed.SetFocus
End Sub

Private Sub dcRuanganOperasi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dcNoKamar.SetFocus
End Sub

Private Sub dcNamaPerujuk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then dtpTglDaftar.SetFocus
End Sub

Private Sub dcRujukanAsal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dcTempatPerujuk.SetFocus
End Sub

Private Sub dcTempatPerujuk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 39 Then KeyAscii = 0
    If KeyAscii = 13 Then dcNamaPerujuk.SetFocus
End Sub

Private Sub dtpTglDaftar_Change()
    dtpTglDaftar.MaxDate = Now
End Sub

Private Sub dtpTglDaftar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dtpTglRencana.SetFocus
End Sub

Private Sub dtpTglDirujuk_Change()
    dtpTglDirujuk.MaxDate = Now
End Sub

Private Sub dtpTglRencana_KeyDown(KeyCode As Integer, Shift As Integer)
 If KeyCode = 13 Then dcJenisOperasi.SetFocus
End Sub

Private Sub loadSubDataCombo()
On Error GoTo errLoadSubDataCombo
    strSQL = "SELECT KdRujukanAsal,RujukanAsal FROM RujukanAsal where statusenabled=1"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcRujukanAsal.RowSource = rs
    dcRujukanAsal.BoundColumn = rs(0).Name
    dcRujukanAsal.ListField = rs(1).Name
    
    strSQL = "SELECT NamaRuangan FROM v_NamaTempatRujukan"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcTempatPerujuk.RowSource = rs
    dcTempatPerujuk.ListField = rs(0).Name
    
    strSQL = "SELECT NamaDokter FROM V_DaftarDokter"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcNamaPerujuk.RowSource = rs
    dcNamaPerujuk.ListField = rs(0).Name
    Set rs = Nothing

    strSQL = "SELECT KdJenisOperasi,JenisOperasi FROM dbo.JenisOperasi WHERE StatusEnabled=1"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcJenisOperasi.RowSource = rs
    dcJenisOperasi.BoundColumn = rs(0).Name
    dcJenisOperasi.ListField = rs(1).Name
    Set rs = Nothing
    
    strSQL = "SELECT KdKamar,NamaKamar FROM dbo.NoKamar WHERE KdRuangan='" & strRuanganPerujuk & "' AND KdKelas='" & mstrKdKelas & "'"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    Set dcNoKamar.RowSource = rs
    dcNoKamar.BoundColumn = rs(0).Name
    dcNoKamar.ListField = rs(1).Name
    Set rs = Nothing
    
Exit Sub
errLoadSubDataCombo:
    Call msubPesanError

End Sub

Private Sub Form_Load()
    On Error GoTo errLoad
'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    Call loadSubDataCombo
        
    dtpTglRencana.Value = Now
    
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

'untuk cek validasi
Private Function funcCekValidasi() As Boolean
    If dcRujukanAsal.Text = "" Then
        MsgBox "Pilihan rujukan asal pasien harus diisi", vbCritical, "Validasi"
        funcCekValidasi = False
        dcRujukanAsal.SetFocus
        Exit Function
    End If
    If dcTempatPerujuk.Text = "" Then
        MsgBox "Pilihan nama tempat perujuk pasien harus diisi", vbCritical, "Validasi"
        funcCekValidasi = False
        dcTempatPerujuk.SetFocus
        Exit Function
    End If
    If dcNamaPerujuk.Text = "" Then
        MsgBox "Pilihan nama perujuk pasien harus diisi", vbCritical, "Validasi"
        funcCekValidasi = False
        dcNamaPerujuk.SetFocus
        Exit Function
    End If
    If Periksa("datacombo", dcJenisOperasi, "Jenis operasi kosong") = False Then funcCekValidasi = False: Exit Function
    If Periksa("datacombo", dcNoKamar, "No Kamar kosong") = False Then funcCekValidasi = False: Exit Function
    If Periksa("datacombo", dcNoBed, "No Bed kosong") = False Then funcCekValidasi = False: Exit Function
    funcCekValidasi = True
End Function

Private Sub Form_Unload(Cancel As Integer)
    'frmCariPasienRujukan.Enabled = True
End Sub

Private Sub sp_RegistrasiBS(ByVal adoCommand As ADODB.Command)
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglDaftar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRujukanAsal", adChar, adParamInput, 2, dcRujukanAsal.BoundText)
        .Parameters.Append .CreateParameter("NamaRujukanAsal", adVarChar, adParamInput, 50, dcTempatPerujuk.Text)
        .Parameters.Append .CreateParameter("NamaPerujuk", adVarChar, adParamInput, 50, dcNamaPerujuk.Text)
        .Parameters.Append .CreateParameter("TglDirujuk", adDate, adParamInput, , Format(dtpTglDirujuk.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, strRuanganPerujuk)
        .Parameters.Append .CreateParameter("IdPegawai", adChar, adParamInput, 10, noidpegawai)
        .Parameters.Append .CreateParameter("NoIBS", adChar, adParamOutput, 10, Null)
        .Parameters.Append .CreateParameter("KdJenisOperasi", adChar, adParamInput, 2, dcJenisOperasi.BoundText)
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, mstrKdKelas)
        .Parameters.Append .CreateParameter("OutputNoAntrian", adChar, adParamOutput, 3, Null)
        .Parameters.Append .CreateParameter("KdKamar", adChar, adParamInput, 4, dcNoKamar.BoundText)
        .Parameters.Append .CreateParameter("NoBed", adChar, adParamInput, 2, dcNoBed.BoundText)
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_RegistrasiIBS"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam Pendaftaran Pasien ke Instalasi Bedah Sentral", vbCritical, "Validasi"
        Else
            If Not IsNull(.Parameters("NoIBS").Value) Then mstrNoIBS = .Parameters("NoIBS").Value
            txtNoLab.Text = mstrNoIBS
            Call Add_HistoryLoginActivity("Add_RegistrasiIBS")
        End If
        Call deleteADOCommandParameters(dbcmd)
        Set dbcmd = Nothing
    End With
End Sub

'Store procedure untuk mengisi rekap kunjungan pasien berdasarkan jenis,rujukan, dan wilayah
Private Function sp_RkpKPsnBJRW(ByVal adoCommand As ADODB.Command) As Boolean
On Error GoTo errLoad
    sp_RkpKPsnBJRW = False
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("KdKelompokPasien", adChar, adParamInput, 2, strKdKelompokPasien)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglDaftar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "A")
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.AM_RekapKunjunganPasienBJRW"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam input Rekap Kunjungan Pasien ke Instalasi Rawat Jalan", vbCritical, "Validasi"
        Else
            sp_RkpKPsnBJRW = True
            Call Add_HistoryLoginActivity("AM_RekapKunjunganPasienBJRW")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    msubPesanError
End Function

'Store procedure untuk mengisi rekap kunjungan pasien berdasarkan status
Private Function sp_RkpKPsnBS(ByVal adoCommand As ADODB.Command) As Boolean
Dim rsS As New ADODB.recordset
    On Error GoTo errLoad
    sp_RkpKPsnBS = False
    strSQL = "SELECT StatusPasien FROM RegistrasiIBS WHERE NoPendaftaran='" & mstrNoPen & "'"
    msubRecFO rsS, strSQL
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("StatusPasien", adChar, adParamInput, 4, rsS(0).Value)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglDaftar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "A")
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.AM_RekapKunjunganPasienBStatus"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam input Rekap Kunjungan Pasien ke Instalasi Rawat Jalan", vbCritical, "Validasi"
        Else
            sp_RkpKPsnBS = True
            Call Add_HistoryLoginActivity("AM_RekapKunjunganPasienBStatus")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    msubPesanError
End Function

'Store procedure untuk mengisi detail rekap kunjungan pasien berdasarkan jenis
Private Function sp_DetRkpKPsnBJ(ByVal adoCommand As ADODB.Command) As Boolean
    On Error GoTo errLoad
    sp_DetRkpKPsnBJ = False
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(dtpTglDaftar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        If typAsuransi.strIdPenjamin <> "" Then
            .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, typAsuransi.strIdPenjamin)
        Else
            .Parameters.Append .CreateParameter("IdPenjamin", adChar, adParamInput, 10, "2222222222")
        End If
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "A")
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.AM_DetailRekapKunjunganPasienBJenis"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam input Rekap Kunjungan Pasien ke Instalasi Rawat Jalan", vbCritical, "Validasi"
        Else
            sp_DetRkpKPsnBJ = True
            Call Add_HistoryLoginActivity("AM_DetailRekapKunjunganPasienBJenis")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    msubPesanError
End Function

'Store procedure untuk mengisi rekapitulasi jenis Operasi ibs
Private Function sp_DetRkpKJOperasiIbs(ByVal adoCommand As ADODB.Command) As Boolean
    Dim rsS As New ADODB.recordset
    On Error GoTo errLoad
    sp_DetRkpKJOperasiIbs = False
    strSQL = "SELECT KdJenisOperasi FROM RegistrasiIBS WHERE NoPendaftaran='" & mstrNoPen & "'"
    msubRecFO rsS, strSQL

    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglDaftar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("KdJenisOperasi", adChar, adParamInput, 4, rsS(0).Value)
        .Parameters.Append .CreateParameter("KdKelompokPasien", adChar, adParamInput, 2, strKdKelompokPasien)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "A")
        .ActiveConnection = dbConn
        .CommandText = "dbo.AM_RekapitulasiJenisOperasiIBS"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam input Rekap Jenis Operasi IBS", vbCritical, "Validasi"
        Else
            sp_DetRkpKJOperasiIbs = True
            Call Add_HistoryLoginActivity("AM_RekapitulasiJenisOperasiIBS")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    msubPesanError
End Function

'Store procedure untuk mengisi rekapitulasi detail rekap kunjungan pasien rujukan
Private Function sp_DetRkpKDetailRKPR(ByVal adoCommand As ADODB.Command) As Boolean
    On Error GoTo errLoad
    sp_DetRkpKDetailRKPR = False
    strSQL = "SELECT KdJenisOperasi FROM RegistrasiIBS WHERE NoPendaftaran='" & mstrNoPen & "'"
    msubRecFO rsS, strSQL

    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("NoPendaftaran", adChar, adParamInput, 10, txtNoPendaftaran.Text)
        .Parameters.Append .CreateParameter("TglPendaftaran", adDate, adParamInput, , Format(dtpTglDaftar.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdSubInstalasi", adChar, adParamInput, 3, mstrKdSubInstalasi)
        .Parameters.Append .CreateParameter("NamaRuangan", adVarChar, adParamInput, 50, dcTempatPerujuk.Text)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "A")
        .ActiveConnection = dbConn
        .CommandText = "dbo.AM_DetailRekapKunjunganPasienBRujukan"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada Kesalahan dalam input Rekap Kunjungan Pasien Berdasarkan Rujukan", vbCritical, "Validasi"
        Else
            sp_DetRkpKDetailRKPR = True
            Call Add_HistoryLoginActivity("AM_DetailRekapKunjunganPasienBRujukan")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Function
errLoad:
    Call deleteADOCommandParameters(adoCommand)
    Set adoCommand = Nothing
    msubPesanError
End Function
