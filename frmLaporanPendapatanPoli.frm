VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "flash8.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmLaporanPendapatanPoli 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Medifirst2000 - Cetak Pendapatan Poli"
   ClientHeight    =   2385
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5520
   Icon            =   "frmLaporanPendapatanPoli.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   5520
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdBatal 
      Caption         =   "&Batal"
      Height          =   495
      Left            =   3360
      TabIndex        =   2
      Top             =   1800
      Width           =   2055
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   495
      Left            =   1200
      TabIndex        =   1
      Top             =   1800
      Width           =   2055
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
   Begin MSComCtl2.DTPicker dtpAwal 
      Height          =   390
      Left            =   120
      TabIndex        =   3
      Top             =   1200
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   688
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "dd MMMM yyyy"
      Format          =   108855299
      UpDown          =   -1  'True
      CurrentDate     =   37760
   End
   Begin MSComCtl2.DTPicker dtpAkhir 
      Height          =   390
      Left            =   3000
      TabIndex        =   4
      Top             =   1200
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   688
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "dd MMMM yyyy"
      Format          =   108789763
      UpDown          =   -1  'True
      CurrentDate     =   37760
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "s/d"
      Height          =   210
      Left            =   2640
      TabIndex        =   5
      Top             =   1200
      Width           =   255
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmLaporanPendapatanPoli.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13335
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmLaporanPendapatanPoli.frx":2328
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   7320
      Picture         =   "frmLaporanPendapatanPoli.frx":4CE9
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
End
Attribute VB_Name = "frmLaporanPendapatanPoli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBatal_Click()
Unload Me
End Sub

Private Sub cmdOK_Click()
strSQL = "select * from V_PendapatanPerUnitRekapRJTMOA where tglbkm between '" & Format(dtpAwal, "yyyy/MM/dd hh:mm:ss") & "' and '" & Format(dtpAkhir, "yyyy/MM/dd hh:mm:ss") & "' and kdruanganpelayanan ='" & mstrKdRuangan & "'"
mdTglAwal = Format(dtpAwal, "yyyy/MM/dd hh:mm:ss")
mdTglAkhir = Format(dtpAkhir, "yyyy/MM/dd hh:mm:ss")
frmCetakLaporanPendapatanPoli.Show
End Sub

Private Sub Form_Load()
    Call centerForm(Me, MDIUtama)

    Call PlayFlashMovie(Me)
    dtpAwal.Value = Format(Now, "yyyy/MM/dd 00:00:00")
    dtpAkhir.Value = Format(Now, "yyyy/MM/dd 23:59:59")
End Sub
