VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakRetur 
   Caption         =   "Medifirst2000"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmCetakRetur.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7000
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5800
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   -1  'True
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   -1  'True
      EnableHelpButton=   -1  'True
   End
End
Attribute VB_Name = "frmCetakRetur"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim bolSuppresDetailSection10 As Boolean

Private Sub Form_Load()
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Resize()
    CRViewer1.Top = 0
    CRViewer1.Left = 0
    CRViewer1.Height = ScaleHeight
    CRViewer1.Width = ScaleWidth
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetak = Nothing
End Sub

Public Sub CetakUlangRetur()
    bolSuppresDetailSection10 = True
    Call CetakUlangJenisKuitansiRetur
End Sub

Public Sub CetakUlangJenisKuitansiRetur()
On Error GoTo errLoad
Dim rptJnsKuitansi As New crJenisKuitansiRetur
    Set rptJnsKuitansi = New crJenisKuitansiRetur
    
    strSQL = "SELECT NoPendaftaran FROM V_RincianTotalDetailBiayaPelayananNotNull " _
        & "WHERE (NoStruk = '" & mstrNoStruk & "')"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    If rs.RecordCount = 0 Then
        MsgBox "No Struk yang dimasukkan tidak terdaftar", vbCritical + vbOKOnly, "Validasi"
        Exit Sub
    End If
    mstrNoPen = rs(0).Value
    strSQL = "SELECT * FROM V_JudulReturStrukPelayananPasien " _
        & "WHERE (NoBKK = '" & mstrNoBKK & "')"
    Set rs = Nothing
    rs.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly
    
    With rptJnsKuitansi
        .txtNoCM.SetText rs("NoCM").Value
        .txtNamaPasien.SetText rs("NamaPasien").Value & " / " & IIf(rs("JK").Value = "P", "Wanita", "Pria")
        .txtUmur.SetText rs("Umur").Value
        If Not IsNull(rs("AlamatLengkap")) Then .txtAlamatPasien.SetText rs("AlamatLengkap")
        .txtNoBKK.SetText rs("NoBKK").Value
        .txtNoBKM.SetText rs("NoBKM").Value
        .txtTglBKM.SetText rs("TglBKK").Value
        .txtPrintTgl.SetText strNKotaRS & ", " & Format(rs("TglBKK"), "dd MMMM yyyy")
        .txtPenjamin.SetText rs("Penjamin").Value
        .txtJenisPasien.SetText rs("JenisPasien").Value
        
        .txtBiayaAdministrasi.SetText Format(rs("AdministrasiRetur").Value, "#,###.00")
        
        Set dbcmd = New ADODB.Command
        Set dbcmd.ActiveConnection = dbConn
        
        dbcmd.CommandText = "sELECT * FROM V_RincianTotalDetailBiayaPelayananNotNull " _
            & "WHERE (NoPendaftaran = '" & mstrNoPen & "') AND (NoStruk='" & mstrNoStruk & "')"
        
        dbcmd.CommandType = adCmdUnknown
        
        .Database.AddADOCommand dbConn, dbcmd
        .txtNamaRS.SetText strNNamaRS
        .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
        .txtAlamat2.SetText strWebsite & ", " & strEmail
        .txtNoStruk.SetText mstrNoStruk
        .txtIdPetugas.SetText noidpegawai
        .txtPetugasKasir.SetText strNmPegawai
        .txtNamaRuangan.SetText IIf(IsNull(rs("Ruangan")), "", rs("Ruangan"))
        
        .txtJmlHarusRetur.SetText Format(rs("JmlHarusDiretur").Value, "#,###.00")
        .txtBiayaAdministrasiBKK.SetText Format(rs("Administrasi").Value, "#,###.00")
        
        .txtBayar.SetText Format(rs("JmlHarusDiretur").Value, "#,###.00")
        
        strSQL = "SELECT JmlPembebasan FROM V_JudulStrukPembayaranPasien WHERE NoBKM = '" & mstrNoBKM & "'"
        Call msubRecFO(dbRst, strSQL)
        .txtPembebasan.SetText Format(dbRst("JmlPembebasan").Value, "#,###.00")
        
        .txtTanggungan.SetText Format(rs("JmlHutangPenjamin").Value, "#,###.00")
        .txtTanggunganRS.SetText Format(rs("JmlTanggunganRS").Value, "#,###.00")
        .txtJumlahRetur.SetText Format(rs("JmlBiayaDiretur").Value, "#,###.00")
        .txtTerbilang.SetText NumToText(CCur(rs("JmlBiayaDiretur")))
        
        .usJenisPelayanan.SetUnboundFieldSource ("{ado.Jenis_Item}")
        .ucBiaya.SetUnboundFieldSource ("{ado.Tarif}") '("{ado.Harga_Item}")
        .ucTarifCito.SetUnboundFieldSource ("{ado.TarifCito}")
        .ucTarifTotal.SetUnboundFieldSource ("{ado.BiayaTotal}")
        .udtanggal.SetUnboundFieldSource ("{ado.TglPelayanan}")
        .usLayanan.SetUnboundFieldSource ("{ado.Nama_Item}")
        .unQty.SetUnboundFieldSource ("{ado.Jml_Item}")
        .usKelas.SetUnboundFieldSource ("{ado.Kelas}")
        .usRuangan.SetUnboundFieldSource ("{ado.Ruangan}")

        If bolSuppresDetailSection10 = True Then
            .Text50.Suppress = False
            .Text51.Suppress = False
            .Text52.Suppress = False
            .Text29.Suppress = False
            .Section10.Suppress = False
        Else
            .Text50.Suppress = True
            .Text51.Suppress = True
            .Text52.Suppress = True
            .Text29.Suppress = True
            .Section10.Suppress = True
        End If
        bolSuppresDetailSection10 = False
        
'        If vLaporan = "Print" Then
'            .PrintOut False
'        Else
            With CRViewer1
                .ReportSource = rptJnsKuitansi
                .ViewReport
                .Zoom 1
            End With
            Screen.MousePointer = vbDefault
'        End If
        
    End With
Exit Sub
errLoad:
    Call msubPesanError
End Sub
