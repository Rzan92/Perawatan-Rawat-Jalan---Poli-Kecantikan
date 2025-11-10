VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmJadwalKontrolPasien 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Jadwal KontrolPasien"
   ClientHeight    =   6225
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11085
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmJadwalKontrolPasien.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   11085
   Begin VB.Frame Frame4 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   27
      Top             =   3240
      Width           =   11055
      Begin VB.CommandButton cmdSimpan 
         Caption         =   "&Simpan"
         Height          =   495
         Left            =   8400
         TabIndex        =   29
         ToolTipText     =   "Tekan Tombol Validasi Data Terlebih Dahulu"
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   9615
         TabIndex        =   28
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame FrmeDetail 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   0
      TabIndex        =   25
      Top             =   4080
      Width           =   11055
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid fgJadwalKontrol 
         Height          =   1575
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   2778
         _Version        =   393216
         Rows            =   50
         Cols            =   5
         FixedCols       =   0
         BackColorFixed  =   8577768
         BackColorBkg    =   16777215
         FocusRect       =   0
         FillStyle       =   1
         SelectionMode   =   1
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   5
         _Band(0).GridLinesBand=   1
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
   End
   Begin VB.Frame frmeJadwal 
      Caption         =   "Jadwal Kontrol Pasien"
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
      TabIndex        =   16
      Top             =   2160
      Width           =   11055
      Begin VB.CommandButton cmdHapus 
         Caption         =   "&Hapus"
         Height          =   495
         Left            =   9615
         TabIndex        =   24
         Top             =   360
         Width           =   1215
      End
      Begin VB.CommandButton cmdTambah 
         Caption         =   "&Tambah"
         Height          =   495
         Left            =   8400
         TabIndex        =   23
         ToolTipText     =   "Tekan Tombol Validasi Data Terlebih Dahulu"
         Top             =   360
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpTglKontrol 
         Height          =   330
         Left            =   120
         TabIndex        =   17
         Top             =   480
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy HH:mm"
         Format          =   150536195
         UpDown          =   -1  'True
         CurrentDate     =   38085
      End
      Begin MSDataListLib.DataCombo dcRuanganTujuan 
         Height          =   330
         Left            =   2520
         TabIndex        =   19
         Top             =   480
         Width           =   2655
         _ExtentX        =   4683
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
      Begin MSDataListLib.DataCombo dcDokterTujuan 
         Height          =   330
         Left            =   5400
         TabIndex        =   21
         Top             =   480
         Width           =   2535
         _ExtentX        =   4471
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Dokter Tujuan"
         Height          =   210
         Left            =   5400
         TabIndex        =   22
         Top             =   240
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Ruangan Tujuan"
         Height          =   210
         Left            =   2520
         TabIndex        =   20
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tanggal Kontrol"
         Height          =   210
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   1290
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Data Pasien"
      Enabled         =   0   'False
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
      TabIndex        =   0
      Top             =   1080
      Width           =   11055
      Begin VB.Frame Frame5 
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
         Height          =   580
         Left            =   8520
         TabIndex        =   5
         Top             =   360
         Width           =   2415
         Begin VB.TextBox txtHari 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1680
            MaxLength       =   6
            TabIndex        =   8
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtBln 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   900
            MaxLength       =   6
            TabIndex        =   7
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtThn 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            MaxLength       =   6
            TabIndex        =   6
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "hr"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   2130
            TabIndex        =   11
            Top             =   270
            Width           =   150
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "bln"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1350
            TabIndex        =   10
            Top             =   270
            Width           =   210
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "thn"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   555
            TabIndex        =   9
            Top             =   270
            Width           =   240
         End
      End
      Begin VB.TextBox txtNoPendaftaran 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   120
         MaxLength       =   10
         TabIndex        =   4
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtNoCM 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         MaxLength       =   12
         TabIndex        =   3
         Top             =   600
         Width           =   1935
      End
      Begin VB.TextBox txtNamaPasien 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   3720
         TabIndex        =   2
         Top             =   600
         Width           =   3375
      End
      Begin VB.TextBox txtSex 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   7200
         TabIndex        =   1
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "No. Pendaftaran"
         Height          =   210
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "No. CM"
         Height          =   210
         Left            =   1680
         TabIndex        =   14
         Top             =   360
         Width           =   585
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nama Pasien"
         Height          =   210
         Left            =   3720
         TabIndex        =   13
         Top             =   360
         Width           =   1020
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Jenis Kelamin"
         Height          =   210
         Left            =   7200
         TabIndex        =   12
         Top             =   360
         Width           =   1065
      End
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmJadwalKontrolPasien.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image5 
      Height          =   945
      Left            =   9240
      Picture         =   "frmJadwalKontrolPasien.frx":368B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image4 
      Height          =   975
      Left            =   1800
      Picture         =   "frmJadwalKontrolPasien.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10215
   End
End
Attribute VB_Name = "frmJadwalKontrolPasien"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim noReservasi As String

Private Sub cmdHapus_Click()
    Dim h As Integer
    Dim j As Integer
    With fgJadwalKontrol
        If .Row = .Rows Then Exit Sub
        If .Row = 0 Then Exit Sub
        If .TextMatrix(.Row, 0) = "" Then Exit Sub

        Call msubRemoveItem(fgJadwalKontrol, .Row)

    End With
End Sub

Private Sub CmdSimpan_Click()
On Error GoTo errSimpanKontrol
    If fgJadwalKontrol.TextMatrix(1, 0) = "" Then Exit Sub
    Dim i As Integer
    With fgJadwalKontrol
        For i = 1 To .Rows - 2
'           If sp_ReservasiPasien(dbcmd, .TextMatrix(i, 0), .TextMatrix(i, 3), .TextMatrix(i, 4)) = False Then Exit Sub
           If sp_JadwalKontrol(dbcmd, .TextMatrix(i, 0), .TextMatrix(i, 3), .TextMatrix(i, 4)) = False Then Exit Sub
 
        Next i
        
    End With
    
    frmeJadwal.Enabled = False
    FrmeDetail.Enabled = False
    cmdSimpan.Enabled = False
    mblnKontrol = True
    
    Exit Sub
errSimpanKontrol:
    Call msubPesanError
End Sub

Private Sub cmdTambah_Click()
    Dim intRowNow, i As Integer
    If dcRuanganTujuan.Text = "" Then Exit Sub
    If Format(dtpTglKontrol.Value, "dd/MM/YYY") = Format(Now, "dd/MM/YYY") Then
        MsgBox "Tanggal Kontrol Harus lebih dari Hari ini", vbExclamation, "Validasi"
        Exit Sub
    End If
    If Periksa("datacombo", dcRuanganTujuan, "Ruangan Tujuan Masih kosong") = False Then Exit Sub
    If Periksa("datacombo", dcDokterTujuan, "Dokter Tujuan Masih kosong") = False Then Exit Sub


    With fgJadwalKontrol
        For i = 1 To .Rows - 1
            If .TextMatrix(i, 0) = dtpTglKontrol.Value And .TextMatrix(i, 3) = dcRuanganTujuan.BoundText Then Exit Sub
'            If .TextMatrix(i, 3) = dcRuanganTujuan.BoundText Then Exit Sub
        Next i
        
        intRowNow = .Rows - 1
        .TextMatrix(intRowNow, 0) = dtpTglKontrol.Value
        .TextMatrix(intRowNow, 1) = dcRuanganTujuan.Text
        .TextMatrix(intRowNow, 2) = dcDokterTujuan.Text
        .TextMatrix(intRowNow, 3) = dcRuanganTujuan.BoundText
        .TextMatrix(intRowNow, 4) = dcDokterTujuan.BoundText

        .Rows = .Rows + 1
        
'        dcRuanganTujuan.Text = ""
        dcDokterTujuan.Text = ""
    End With
End Sub

Private Sub cmdTutup_Click()
    Unload Me
    
End Sub

Private Sub dcDokterTujuan_GotFocus()
    If dcRuanganTujuan.BoundText = "" Then Exit Sub
    
    strSQL = "select distinct KdDokter,NamaLengkap from V_JadwalPraktekDokterNew where Kdruangan='" & dcRuanganTujuan.BoundText & "'"
    Call msubDcSource(dcDokterTujuan, dbRst, strSQL)

End Sub

Private Sub dcRuanganTujuan_Change()
    dcDokterTujuan.Text = ""
End Sub

Private Sub Form_Load()
On Error GoTo errLoad
'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)

    dtpTglKontrol.Value = Format(Now, "dd/MM/yyyy hh:mm:ss")
    dtpTglKontrol.MinDate = Format(Now, "dd/MM/yyyy hh:mm:ss")
    Call subSetGidJadwal
    
    strSQL = "SELECT KdRuangan,NamaRuangan FROM V_RuanganTujuanKontrol where Expr1='1'"   'And kdruangan ='" & mstrKdRuangan & "'
    Call msubDcSource(dcRuanganTujuan, dbrs, strSQL)
    dcRuanganTujuan.Text = dbrs(1).Value
    
'    strSQL = "select KodeDokter,NamaDokter from V_DaftarDokter"
'    Call msubDcSource(dcDokterTujuan, dbRst, strSQL)

    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

'untuk set grid pelayanan
Private Sub subSetGidJadwal()
    With fgJadwalKontrol
        .Clear
        .Rows = 2
        .Cols = 5
        .TextMatrix(0, 0) = "Tgl Kontrol"
        .TextMatrix(0, 1) = "Ruangan Tujuan"
        .TextMatrix(0, 2) = "Dokter Tujuan"
        .TextMatrix(0, 3) = "KdRuagnan"
        .TextMatrix(0, 4) = "KdDokter"

        .ColWidth(0) = 2500
        .ColWidth(1) = 3000
        .ColWidth(2) = 3500
        .ColWidth(3) = 0
        .ColWidth(4) = 0
    End With
End Sub

'Store procedure untuk mengisi reservasi pasien
Function sp_ReservasiPasien(ByVal adoCommand As ADODB.Command, f_TglKontrol As Date, f_KdRuaganKontrol As String, f_IdDokterTujuan As String) As Boolean
On Error GoTo errSpResevasiPasien
 sp_ReservasiPasien = True
 Set adoCommand = New ADODB.Command
    strSQL = "select Title from pasien where nocm='" & txtNoCM.Text & "'"
    Call msubRecFO(rs, strSQL)
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoReservasi", adInteger, adParamInput, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("Title", adVarChar, adParamInput, 4, IIf(rs.EOF = True, "", rs(0)))
        .Parameters.Append .CreateParameter("NamaLengkap", adVarChar, adParamInput, 50, txtNamaPasien.Text)
        If txtSex.Text = "Laki-Laki" Then
            .Parameters.Append .CreateParameter("JenisKelamin", adChar, adParamInput, 2, "01")
        Else
            .Parameters.Append .CreateParameter("JenisKelamin", adChar, adParamInput, 2, "02")
        End If
        .Parameters.Append .CreateParameter("TglLahir", adDate, adParamInput, , Format(strTglLahir, "yyyy-MM-dd"))
        .Parameters.Append .CreateParameter("TglPemesanan", adDate, adParamInput, , Format(Now, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, f_KdRuaganKontrol)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, f_IdDokterTujuan)
        .Parameters.Append .CreateParameter("TglMasuk", adDate, adParamInput, , Format(f_TglKontrol, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("Keterangan", adVarChar, adParamInput, 150, "Pasien Kontrol")
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("NoTlp", adVarChar, adParamInput, 15, Null)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, "A")
        .Parameters.Append .CreateParameter("OutputNoReservasi", adInteger, adParamOutput, , Null)
        .Parameters.Append .CreateParameter("OutputNoAntrian", adVarChar, adParamOutput, 3, Null)
        .Parameters.Append .CreateParameter("StatusDaftar", adVarChar, adParamInput, 1, "T")
        .Parameters.Append .CreateParameter("KdKelas", adChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("KdKamar", adChar, adParamInput, 4, Null)
        .Parameters.Append .CreateParameter("NoBed", adChar, adParamInput, 2, Null)
        .Parameters.Append .CreateParameter("StatusReservasi", adChar, adParamInput, 1, "Y")

        .ActiveConnection = dbConn
        .CommandText = "AUD_ReservasiPasien"
        .CommandType = adCmdStoredProc
        .Execute
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data", vbCritical, "Validasi"
             sp_ReservasiPasien = False
        Else
            noReservasi = .Parameters("OutputNoReservasi").Value
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
'    MousePointer = vbDefault
    Exit Function
errSpResevasiPasien:
    Call msubPesanError
     sp_ReservasiPasien = False
End Function

Function sp_JadwalKontrol(ByVal adoCommand As ADODB.Command, f_TglKontrol As Date, f_KdRuaganKontrol As String, f_IdDokterTujuan As String) As Boolean
On Error GoTo errSpJadwalKontrol
 sp_JadwalKontrol = True
 Set adoCommand = New ADODB.Command
    
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoReservasi", adInteger, adParamInput, , Null)
        .Parameters.Append .CreateParameter("NoCM", adVarChar, adParamInput, 12, txtNoCM.Text)
        .Parameters.Append .CreateParameter("KdRuanganTerakhir", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("TglKontrol", adDate, adParamInput, , Format(f_TglKontrol, "yyyy-MM-dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuanganKontrol", adChar, adParamInput, 3, f_KdRuaganKontrol)
        .Parameters.Append .CreateParameter("IdDokter", adChar, adParamInput, 10, f_IdDokterTujuan)

        .ActiveConnection = dbConn
        .CommandText = "Add_JadwalPasienKontrol"
        .CommandType = adCmdStoredProc

'        dbConn.BeginTrans
        .Execute
'        dbConn.RollbackTrans
        
        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data", vbCritical, "Validasi"
             sp_JadwalKontrol = False
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
'    MousePointer = vbDefault
    Exit Function
errSpJadwalKontrol:
    Call msubPesanError
     sp_JadwalKontrol = False
End Function

Private Sub Form_Unload(Cancel As Integer)
    frmPasienPulangRJ.Enabled = True
End Sub
