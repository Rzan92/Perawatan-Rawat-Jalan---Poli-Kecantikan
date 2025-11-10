VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmChangeRuangan 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ganti ruangan"
   ClientHeight    =   3150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3810
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmChangeRuangan.frx":0000
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3150
   ScaleWidth      =   3810
   Begin VB.Frame fraButton 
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
      TabIndex        =   2
      Top             =   2160
      Width           =   3795
      Begin VB.CommandButton cmdCetak 
         Caption         =   "&Pindah Ruangan"
         Height          =   615
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   1665
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   615
         Left            =   1800
         TabIndex        =   1
         Top             =   240
         Width           =   1695
      End
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   4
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
   Begin VB.Frame fraPeriode 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   0
      TabIndex        =   3
      Top             =   1080
      Width           =   3795
      Begin MSDataListLib.DataCombo dcRuangan 
         Height          =   360
         Left            =   240
         TabIndex        =   5
         Top             =   600
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label1 
         Caption         =   "Ruangan"
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   7560
      Picture         =   "frmChangeRuangan.frx":0CCA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmChangeRuangan.frx":1A52
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmChangeRuangan.frx":4413
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9495
   End
End
Attribute VB_Name = "frmChangeRuangan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCetak_Click()
    strNKdRuangan = dcRuangan.BoundText
    strNNamaRuangan = dcRuangan.Text
    mstrKdRuangan = strNKdRuangan
    mstrNamaRuangan = strNNamaRuangan
    Call msubRecFO(rs, "Select KdInstalasi FROM Ruangan WHERE KdRuangan = '" & mstrKdRuangan & "'")
    If rs.EOF = True Then mstrKdInstalasiLogin = "" Else mstrKdInstalasiLogin = rs("KdInstalasi").Value
    mstrKdInstalasiNonMedis = "05"
    MDIUtama.StatusBar1.Panels(2).Text = "Nama Ruangan : " & mstrNamaRuangan
    Unload Me
End Sub

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call PlayFlashMovie(Me)
    Call centerForm(Me, MDIUtama)
    Set rs = Nothing
    rs.Open "select KdRuangan, NamaRuangan from V_LoginAplikasiPoliklinik order by NamaRuangan ASC ", dbConn, adOpenStatic, adLockReadOnly
'    rs.Open "SELECT TOP(100)PERCENT KdRuangan, NamaRuangan, KdInstalasi From dbo.Ruangan WHERE KdInstalasi = '44' ORDER BY NamaRuangan", dbConn, adOpenStatic, adLockReadOnly

    Set dcRuangan.RowSource = rs
    dcRuangan.BoundColumn = rs(0).Name
    dcRuangan.ListField = rs(1).Name
    dcRuangan.BoundText = mstrKdRuangan
    Set rs = Nothing
End Sub
