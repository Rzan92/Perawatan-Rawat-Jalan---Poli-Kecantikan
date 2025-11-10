VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmHasilLab 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Hasil Lab. PK Pasien"
   ClientHeight    =   10005
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   19200
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmHasilLab.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   10005
   ScaleMode       =   0  'User
   ScaleWidth      =   22755.55
   Begin VB.Frame fraPasien 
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
      Height          =   2535
      Left            =   1920
      TabIndex        =   3
      Top             =   2160
      Visible         =   0   'False
      Width           =   11895
      Begin MSDataGridLib.DataGrid dgDataPasien 
         Height          =   2175
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   3836
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         HeadLines       =   2
         RowHeight       =   16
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
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      Caption         =   "PETUNJUK PENGGUNAAN:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   21
      Top             =   9120
      Width           =   19215
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "HASIL"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   15050
         TabIndex        =   27
         Top             =   360
         Width           =   570
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "TAMPILKAN HASIL PEMERIKSAAN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   9360
         TabIndex        =   26
         Top             =   360
         Width           =   3105
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "KUNJUNGAN PASIEN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   6240
         TabIndex        =   25
         Top             =   360
         Width           =   1800
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "NO. RM"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1095
         TabIndex        =   24
         Top             =   360
         Width           =   675
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "DATA PASIEN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2670
         TabIndex        =   23
         Top             =   360
         Width           =   1245
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   $"frmHasilLab.frx":0CCA
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   240
         TabIndex        =   22
         Top             =   360
         Width           =   14745
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6735
      Left            =   0
      TabIndex        =   9
      Top             =   2280
      Width           =   19215
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "HASIL"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6495
         Left            =   3360
         TabIndex        =   12
         Top             =   120
         Width           =   15735
         Begin MSFlexGridLib.MSFlexGrid fgDetailHasilPasien 
            Height          =   6015
            Left            =   120
            TabIndex        =   13
            Top             =   360
            Width           =   15495
            _ExtentX        =   27331
            _ExtentY        =   10610
            _Version        =   393216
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
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "KUNJUNGAN PASIEN"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6495
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   3255
         Begin VB.CommandButton cmdDetaiPemeriksaan 
            Appearance      =   0  'Flat
            BackColor       =   &H80000003&
            Caption         =   "Tampilkan Hasil Pemeriksaan"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   120
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   5880
            Width           =   3015
         End
         Begin MSFlexGridLib.MSFlexGrid fgRiwayatPasien 
            Height          =   5415
            Left            =   120
            TabIndex        =   11
            Top             =   360
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   9551
            _Version        =   393216
            FixedCols       =   0
            AllowBigSelection=   0   'False
            FocusRect       =   0
            HighLight       =   2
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
         End
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "DATA PASIEN"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   0
      TabIndex        =   1
      Top             =   1200
      Width           =   19215
      Begin VB.CommandButton cmdTutup 
         BackColor       =   &H00C0C0FF&
         Caption         =   "Tutup"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   17880
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtAlamat 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   10080
         TabIndex        =   19
         Top             =   600
         Width           =   6495
      End
      Begin VB.TextBox txtTglLahir 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8280
         TabIndex        =   17
         Top             =   600
         Width           =   1695
      End
      Begin VB.TextBox txtSex 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6960
         TabIndex        =   15
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtNamaPasien 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1920
         TabIndex        =   4
         Top             =   600
         Width           =   4935
      End
      Begin VB.CommandButton cmdCari 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         Caption         =   "Cari"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   16680
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtNoCM 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         MaxLength       =   8
         TabIndex        =   2
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Alamat:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   10080
         TabIndex        =   20
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tgl. Lahir:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   8280
         TabIndex        =   18
         Top             =   360
         Width           =   810
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Jenis Kelamin:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   6960
         TabIndex        =   16
         Top             =   360
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         BackStyle       =   0  'Transparent
         Caption         =   "Nama Pasien:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1920
         TabIndex        =   14
         Top             =   360
         Width           =   1080
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No. RM:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   645
      End
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmHasilLab.frx":0DA6
      Stretch         =   -1  'True
      Top             =   0
      Width           =   17415
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmHasilLab.frx":2404
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
End
Attribute VB_Name = "frmHasilLab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strNoLab As String
Dim strTanggal As String
Dim started As Integer
Dim stopped As Integer
Dim intJmlPasien As Long

Private Sub cmdDetaiPemeriksaan_Click()
    Call subLoadRiwayatHasilPemeriksaanLis
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dgDataPasien_DblClick()
    Call dgDataPasien_KeyPress(13)
    fraPasien.Visible = False
End Sub

Private Sub dgDataPasien_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If intJmlPasien = 0 Then Exit Sub
        txtNamaPasien.Text = dgDataPasien.Columns(1).Value
        txtNoCM.Text = dgDataPasien.Columns(0).Value
        txtSex.Text = dgDataPasien.Columns(2).Value
        txtTglLahir.Text = dgDataPasien.Columns(3).Value
        txtAlamat.Text = dgDataPasien.Columns(4).Value
        
        If txtNoCM.Text = "" Then
            dgDataPasien.SetFocus
        End If
    End If
End Sub

Private Sub dgDataPasien_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        If dgDataPasien.Visible = False Then Exit Sub
        txtNamaPasien.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Call centerForm(Me, MDIUtama)
End Sub

Private Sub cmdCari_Click()
    If txtNoCM.Text = "" Then MsgBox "No RM kosong", vbExclamation: Exit Sub
    Call getDataPasien
    Call loadHasilPeriksa
    fraPasien.Visible = False
End Sub

Public Sub loadHasilPeriksa()
On Error GoTo errLoad
    strSQL = "SELECT DISTINCT [No Laboratorium], Tanggal FROM V_Hasil_LIS WHERE NoRM like '%" & txtNoCM.Text & "%' ORDER BY tanggal DESC"
    Set rs = Nothing
    
    Call msubRecFO(rs, strSQL)
    Call clearflex
    Call setLvGrid
    
    MousePointer = vbDefault
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Public Sub setLvGrid()
On Error GoTo hell
    Dim i As Integer
    
    With fgRiwayatPasien
        .RowHeight(0) = 500
        
        .TextMatrix(0, 0) = "No. Lab"
        .TextMatrix(0, 1) = "Tanggal"
        
        .ColWidth(0) = 1240
        .ColWidth(1) = 1700
        
        If (rs.EOF = True) Then Exit Sub
        rs.MoveFirst
        Me.Enabled = False
        
        If rs.RecordCount <> 0 Then
            For i = 0 To rs.RecordCount - 1
                MousePointer = vbHourglass
                .Rows = i + 2
    
                .TextMatrix(i + 1, 0) = IIf(IsNull(rs(0)) = True, "", rs(0))
                .TextMatrix(i + 1, 1) = rs(1)
                rs.MoveNext
            Next i
        End If
        Me.Enabled = True
    End With
Exit Sub
hell:
    Me.Enabled = True
    Call msubPesanError
End Sub

Private Sub fgRiwayatPasien_Click()
    If fgRiwayatPasien.Row > fgRiwayatPasien.RowSel Then
        started = fgRiwayatPasien.RowSel
        stopped = fgRiwayatPasien.Row
    Else
        started = fgRiwayatPasien.Row
        stopped = fgRiwayatPasien.RowSel
    End If

    For i = started To stopped
        strNoLab = fgRiwayatPasien.TextMatrix(i, 0)
        strTanggal = fgRiwayatPasien.TextMatrix(i, 1)
    Next i
    
    fgRiwayatPasien.RowSel = fgRiwayatPasien.Row
End Sub

Private Sub clearflex()
    fgRiwayatPasien.Rows = 2
    fgDetailHasilPasien.Rows = 1
End Sub

Public Sub subLoadRiwayatHasilPemeriksaanLis()
On Error GoTo hell
    strFilter = " [No Laboratorium] = '" & strNoLab & "' AND Tanggal = '" & strTanggal & "'"
    strSQL = "Select NoRM,Tanggal,[Nama Pasien], [No Laboratorium], Pemeriksaan, Hasil, [Hasil Mikrobiologi], Satuan, [Nilai Rujukan], FLAG from V_Hasil_LIS where " & strFilter & " ORDER BY [No Laboratorium] desc,DISP_SEQ"
    Set rsabc = Nothing
    Call msubRecFO(rsabc, strSQL)
    Call subSetDetailGrid
    
    MousePointer = vbDefault
Exit Sub
hell:
    Call msubPesanError
End Sub

Public Sub subSetDetailGrid()
On Error GoTo hell
    With fgDetailHasilPasien
       If (refreshOtomatis = True) Then
       Else
           .Rows = 1
       End If
        
        .Cols = 10
        
        .RowHeight(0) = 500
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Tanggal"
        .TextMatrix(0, 2) = "Nama Pasien"
        .TextMatrix(0, 3) = "No. Laboratorium"
        .TextMatrix(0, 4) = "Pemeriksaan"
        .TextMatrix(0, 5) = "Hasil"
        .TextMatrix(0, 6) = "Hasil Mikrobiologi"
        .TextMatrix(0, 7) = "Satuan"
        .TextMatrix(0, 8) = "Nilai Rujukan"
        .TextMatrix(0, 9) = "FLAG"
            
        .ColWidth(0) = 0
        .ColWidth(1) = 2000
        .ColWidth(2) = 0
        .ColWidth(3) = 1600
        .ColWidth(4) = 2500
        .ColWidth(5) = 1500
        .ColWidth(6) = 1500
        .ColWidth(7) = 1500
        .ColWidth(8) = 2000
        .ColWidth(9) = 800
                
        If (rsabc.EOF = True) Or (rsabc.RecordCount = 0) Then MousePointer = vbDefault: Exit Sub
        rsabc.MoveFirst
        Me.Enabled = False
        For i = 0 To rsabc.RecordCount - 1
            MousePointer = vbHourglass
            .Rows = i + 2

            .TextMatrix(i + 1, 0) = IIf(IsNull(rsabc(0)) = True, "", rsabc(0))
            .TextMatrix(i + 1, 1) = rsabc(1)
            .TextMatrix(i + 1, 2) = IIf(IsNull(rsabc(2)) = True, "", rsabc(2))
            .TextMatrix(i + 1, 3) = IIf(IsNull(rsabc(3)) = True, "", rsabc(3))
            .TextMatrix(i + 1, 4) = IIf(IsNull(rsabc(4)) = True, "", rsabc(4))
            .TextMatrix(i + 1, 5) = IIf(IsNull(rsabc(5)) = True, "", rsabc(5))
            .TextMatrix(i + 1, 6) = IIf(IsNull(rsabc(6)) = True, "", rsabc(6))
            .TextMatrix(i + 1, 7) = IIf(IsNull(rsabc(7)) = True, "", rsabc(7))
            .TextMatrix(i + 1, 8) = IIf(IsNull(rsabc(8)) = True, "", rsabc(8))
            .TextMatrix(i + 1, 9) = IIf(IsNull(rsabc(9)) = True, "", rsabc(9))
            
            DoEvents
            MousePointer = vbHourglass
            
            strsqlx = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "'"
            Call msubRecFO(rscek, strsqlx)
            If rscek.EOF = False Then
                .Row = i + 1
                .Col = 5
        
                strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag in ('H','L')"
                Call msubRecFO(rs1, strSQL10)
                If rs1.RecordCount <> 0 Then .CellBackColor = vbYellow
    
                strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag in ('HH','LL')"
                Call msubRecFO(rs1, strSQL10)
                If rs1.RecordCount <> 0 Then .CellBackColor = vbRed
                
                strSQL10 = "select Flag from V_Hasil_LIS where [No Laboratorium] = '" & .TextMatrix(i + 1, 3) & "' and Pemeriksaan = '" & .TextMatrix(i + 1, 4) & "' and Flag = '*' "
                Call msubRecFO(rs1, strSQL10)
                If rs1.RecordCount <> 0 Then .CellBackColor = vbYellow
                
            End If
            rsabc.MoveNext
    DoEvents
    MousePointer = vbHourglass
    Next i
    Me.Enabled = True
    End With
    MousePointer = vbDefault
    
Exit Sub
hell:
    MousePointer = vbDefault
    Me.Enabled = True
    Call msubPesanError
End Sub

Private Sub getDataPasien()
On Error GoTo errLoad
    
    strSQL = "select NamaLengkap, left(cast(TglLahir as date),10) as TglLahir, Alamat, JenisKelamin from pasien where NoCM LIKE '%" & txtNoCM.Text & "'"
    Call msubRecFO(rs, strSQL)
    
    If rs.EOF = True Then
        MsgBox "Data pasien tidak ditemukan", vbExclamation
        Exit Sub
    End If
    
    txtNamaPasien.Text = rs("NamaLengkap").Value
    txtSex.Text = IIf(rs("JenisKelamin").Value = "P", "Perempuan", "Laki - laki")
    txtTglLahir.Text = rs("TglLahir").Value
    txtAlamat.Text = rs("Alamat").Value
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtNamaPasien_Change()
    On Error GoTo errLoad
    fraPasien.Visible = True
    strSQL = "select NoCM, NamaLengkap, JenisKelamin, TglLahir, Alamat from pasien where (NoCM like '%" & txtNoCM.Text & "%' and NamaLengkap like '%" & txtNamaPasien.Text & "%')"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    intJmlPasien = rs.RecordCount
    Set dgDataPasien.DataSource = rs
    With dgDataPasien
        .Columns(0).Width = 1200
        .Columns(1).Width = 3500
        .Columns(2).Width = 800
        .Columns(3).Width = 1400
        .Columns(4).Width = 3000
    End With
    Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtNoCM_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then If Len(txtNoCM.Text) >= 6 Then Call cmdCari_Click
End Sub
