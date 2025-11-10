VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmPengaduan 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Form Pengaduan"
   ClientHeight    =   5580
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13095
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmPengaduan.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "frmPengaduan.frx":0CCA
   ScaleHeight     =   5580
   ScaleWidth      =   13095
   Begin TabDlg.SSTab SSTab1 
      Height          =   4335
      Left            =   120
      TabIndex        =   0
      Top             =   1080
      Width           =   12885
      _ExtentX        =   22728
      _ExtentY        =   7646
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Pengaduan"
      TabPicture(0)   =   "frmPengaduan.frx":5226
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdTutup"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdSimpan"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "txtpengirim"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "txtPengaduan"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "txtKdPengaduan"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "List Pengaduan"
      TabPicture(1)   =   "frmPengaduan.frx":5242
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cmdAnalisadanSolusi"
      Tab(1).Control(1)=   "Command1"
      Tab(1).Control(2)=   "Command3"
      Tab(1).Control(3)=   "Command2"
      Tab(1).Control(4)=   "DataGrid1"
      Tab(1).ControlCount=   5
      Begin VB.CommandButton cmdAnalisadanSolusi 
         Caption         =   "Analisa dan Solusi"
         Height          =   495
         Left            =   -74880
         TabIndex        =   12
         Top             =   3600
         Width           =   1695
      End
      Begin VB.TextBox txtKdPengaduan 
         Height          =   495
         Left            =   480
         TabIndex        =   11
         Top             =   1680
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   -63720
         TabIndex        =   7
         Top             =   3600
         Width           =   1335
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Hapus"
         Height          =   495
         Left            =   -65160
         TabIndex        =   9
         Top             =   3600
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Ubah"
         Height          =   495
         Left            =   -66480
         TabIndex        =   8
         Top             =   3600
         Width           =   1335
      End
      Begin VB.TextBox txtPengaduan 
         Appearance      =   0  'Flat
         Height          =   2370
         Left            =   2040
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   600
         Width           =   10815
      End
      Begin VB.TextBox txtpengirim 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   2040
         TabIndex        =   3
         Top             =   3120
         Width           =   3015
      End
      Begin VB.CommandButton cmdSimpan 
         Caption         =   "&Simpan"
         Height          =   495
         Left            =   9960
         TabIndex        =   2
         Top             =   3600
         Width           =   1335
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   11280
         TabIndex        =   1
         Top             =   3600
         Width           =   1335
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   3015
         Left            =   -74880
         TabIndex        =   10
         Top             =   480
         Width           =   12615
         _ExtentX        =   22251
         _ExtentY        =   5318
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pengaduan / Request :"
         Height          =   210
         Left            =   120
         TabIndex        =   6
         Top             =   600
         Width           =   1905
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nama Pengirim :"
         Height          =   210
         Left            =   690
         TabIndex        =   5
         Top             =   3180
         Width           =   1320
      End
   End
   Begin VB.Image Image3 
      Height          =   945
      Left            =   12840
      Picture         =   "frmPengaduan.frx":525E
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmPengaduan.frx":5FE6
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13095
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   7680
      Picture         =   "frmPengaduan.frx":7644
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
End
Attribute VB_Name = "frmPengaduan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Const NamaModul As String = "Rawat Jalan"

Private Sub cmdAnalisadanSolusi_Click()
    MsgBox "Analisa : " & DataGrid1.Columns("analis") & vbCrLf & "Solusi : " & DataGrid1.Columns("Solusi"), vbInformation, "..:."
End Sub

Private Sub CmdSimpan_Click()
    'INSERT INTO Pengaduan
    'Values(<KdPengaduan, char(10),>           ,<TglPengaduan, datetime,>           ,<Pengaduan, varchar(255),>
    '       ,<Pengirim, varchar(100),>           ,<IdPengirim, char(10),>           ,<KdRuangan, char(3),>
    '       ,<Modul, varchar(50),>
    '       ,<Analis, varchar(255),>
    '       ,<Solusi, varchar(255),>
    '       ,<TglSelesai, datetime,>
    '       ,<IdAdmin, char(10),>
    '       ,<Status, tinyint,>)
    
    If txtPengaduan.Text = "" Then Exit Sub
    If txtpengirim.Text = "" Then Exit Sub
    Call sp_Pengaduan(dbcmd)
    txtPengaduan.Text = ""
    txtpengirim.Text = ""
    MsgBox "Pengaduan terkirim.", vbInformation, "Pengaduan"
End Sub

Private Sub sp_Pengaduan(ByVal adoCommand As ADODB.Command)
On Error GoTo errLoad
Set adoCommand = New ADODB.Command
    With adoCommand
        .Parameters.Append .CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("KdPengaduan", adVarChar, adParamInput, 10, IIf(txtKdPengaduan.Text = "", Null, txtKdPengaduan.Text))
        .Parameters.Append .CreateParameter("TglPengaduan", adDate, adParamInput, , Format(Now(), "yyyy-mm-dd hh:nn"))
        .Parameters.Append .CreateParameter("Pengaduan", adVarChar, adParamInput, 255, txtPengaduan.Text)
        .Parameters.Append .CreateParameter("Pengirim", adVarChar, adParamInput, 100, txtpengirim.Text)
        .Parameters.Append .CreateParameter("IdPengirim", adChar, adParamInput, 20, strIDPegawai)
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("Modul", adVarChar, adParamInput, 50, NamaModul)
        .Parameters.Append .CreateParameter("Analis", adVarChar, adParamInput, 255, Null)
        .Parameters.Append .CreateParameter("Solusi", adVarChar, adParamInput, 255, Null)
        .Parameters.Append .CreateParameter("TglSelesai", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("IdAdmin", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("StatusPengaduan", adInteger, adParamInput, , 0)
        .Parameters.Append .CreateParameter("status", adChar, adParamInput, 1, "A")
        
        .ActiveConnection = dbConn
        .CommandText = "dbo.Aud_Pengaduan"
        .CommandType = adCmdStoredProc
        .Execute

        If Not (.Parameters("RETURN_VALUE").Value = 0) Then
            MsgBox "Ada kesalahan dalam pemasukan data Detail Pasien", vbCritical, "Validasi"
        Else
            Call Add_HistoryLoginActivity("Aud_Pengaduan")
        End If
        Call deleteADOCommandParameters(adoCommand)
        Set adoCommand = Nothing
    End With
    Exit Sub
errLoad:
    Call msubPesanError
'    Resume 0
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub Command2_Click()
    If DataGrid1.Columns("StatusPengaduan") <> "0" Then MsgBox "Pengaduan yang sudah di balas tidak bisa di ubah/dihapus.": Exit Sub
    SSTab1.Tab = 0
    txtPengaduan.Text = DataGrid1.Columns(2)
    txtpengirim.Text = DataGrid1.Columns(3)
    txtKdPengaduan.Text = DataGrid1.Columns(0)
End Sub

Private Sub Command3_Click()
    If DataGrid1.Columns("StatusPengaduan") <> "0" Then MsgBox "Pengaduan yang sudah di balas tidak bisa di ubah/dihapus.": Exit Sub
    If MsgBox("Hapus pengaduan ?", vbYesNo, "Hapus") = vbNo Then Exit Sub
    strSQL = "delete from pengaduan where kdpengaduan ='" & DataGrid1.Columns(0) & "'"
    Call msubRecFO(rs, strSQL)
    MsgBox "Hapus berhasil.!", vbInformation
    Call LoadDataGrid
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error Resume Next
    If DataGrid1.Columns("StatusPengaduan") = 1 Then
        cmdAnalisadanSolusi.Enabled = True
    Else
        cmdAnalisadanSolusi.Enabled = False
    End If
End Sub

Private Sub Form_Load()
On Error GoTo pesan

'    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    SSTab1.Tab = 0
    
    Exit Sub
pesan:
    Call msubPesanError
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    Select Case SSTab1.Tab
    Case 0
    
    Case 1
       Call LoadDataGrid
    End Select
End Sub

Private Sub LoadDataGrid()
    strSQL = "select * from Pengaduan where Modul='" & NamaModul & "'"
    Call msubRecFO(rs, strSQL)
    Set DataGrid1.DataSource = rs
    With DataGrid1
        .Columns(0).Width = 0
        .Columns(1).Width = 2100
        .Columns(2).Width = 7000
        .Columns(3).Width = 2000
        .Columns(4).Width = 0
        .Columns(5).Width = 0
        .Columns(6).Width = 0
        .Columns(7).Width = 0
        .Columns(8).Width = 0
        .Columns(9).Width = 0
        .Columns(10).Width = 0
        .Columns(11).Width = 0
    End With
End Sub
