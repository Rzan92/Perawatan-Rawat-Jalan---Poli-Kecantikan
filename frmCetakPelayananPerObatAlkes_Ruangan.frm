VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakPelayananPerObatAlkes_Ruangan 
   Caption         =   "Medifirst2000 - Laporan"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmCetakPelayananPerObatAlkes_Ruangan.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7000
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5800
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   0   'False
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   0   'False
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "frmCetakPelayananPerObatAlkes_Ruangan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rptPelayananPerObatAlkes As crPelayananPerSMF_Ruangan

Private Sub Form_Load()
    Me.WindowState = 2
    Screen.MousePointer = vbHourglass
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn
    
    Me.Caption = "Medifirst2000 - Cetak Laporan Pelayanan Obat Alkes-->Ruangan"
    Set rptPelayananPerObatAlkes = New crPelayananPerSMF_Ruangan
    
    'sqlnya dari frmdaftar
    dbcmd.CommandText = strSQL
    dbcmd.CommandType = adCmdText
    With rptPelayananPerObatAlkes
        .Database.AddADOCommand dbConn, dbcmd
        .txtNamaRS.SetText strNNamaRS
        .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
        .txtAlamat2.SetText strWebsite & ", " & strEmail
        .txtPeriode.SetText Format(mdTglAwal, "dd MMMM yyyy HH:mm") & " s/d " & Format(mdTglAkhir, "dd MMMM yyyy HH:mm")
        .txtPeriodeFooter.SetText "Periode : " & Format(mdTglAwal, "dd MMMM yyyy HH:mm") & " s/d " & Format(mdTglAkhir, "dd MMMM yyyy HH:mm")
        .txtJudul.SetText "LAPORAN PELAYANAN OBAT ALKES --> RUANGAN"
        'jenis kelas pav atau non pav
        If frmDaftarPelayananPerObatAlkes_Unit.chkKelasPelayanan.Value = vbChecked Then
            .usJenisKasir.SetUnboundFieldSource ("{ado.JenisKelas}")
            .txtJenisKasir.SetText "Jenis Kelas       : " & frmDaftarPelayananPerObatAlkes_Unit.dcKelasPelayanan.Text
            .Subreport1_usSubRow1.SetUnboundFieldSource ("{ado.JenisKelas}")
        Else
            .usJenisKasir.SetUnboundFieldSource ("{ado.JenisKelas}")
            .txtJenisKasir.SetText "Jenis Kelas       : Pavilian dan Non Paviliun"
            .Subreport1_usSubRow1.SetUnboundFieldSource ("{ado.JenisKelas}")
        End If
        
        .txtNamaKasir.SetText "Ruangan Kasir : Semua Kasir"
        
        'group by berdasarkan opt yang dipilih
        If frmDaftarPelayananPerObatAlkes_Unit.optJenisPasien.Value = True Then
            .usJenisPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
            .txtJenisPasien.SetText "Group By        : Jenis Pasien"
            .txtkriteria.SetText "Jenis Pasien"
            .Subreport1_usSubRow2.SetUnboundFieldSource ("{ado.JenisPasien}")
        ElseIf frmDaftarPelayananPerObatAlkes_Unit.optInstalasiAwal.Value = True Then
            .usJenisPasien.SetUnboundFieldSource ("{ado.InstalasiAsal}")
            .txtJenisPasien.SetText "Group By        : Instalasi Asal"
             .txtkriteria.SetText "Instalasi Asal"
            .Subreport1_usSubRow2.SetUnboundFieldSource ("{ado.InstalasiAsal}")
        End If
        .txtgroup.SetText "Komponen Unit"
        .txtkomponen.SetText "Ruangan"
        .UsPenjamin.SetUnboundFieldSource ("{ado.Penjamin}")
'        .usRuanganAsal.SetUnboundFieldSource ("{ado.RuanganAsal}")
        .usKomponenUnit.SetUnboundFieldSource ("{ado.KomponenUnit}")
        .ucBayar.SetUnboundFieldSource ("{ado.TotalBayar}")
        .usRuangan.SetUnboundFieldSource ("{ado.RuanganPelayanan}")
        .usKomponenTarif.SetUnboundFieldSource ("{ado.KomponenTarif}")
'        settingreport rptPelayananPerObatAlkes, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
    End With
    Set dbCmdSubReport = New ADODB.Command
    dbCmdSubReport.CommandText = strSQL
    dbCmdSubReport.CommandType = adCmdText
    rptPelayananPerObatAlkes.Subreport1.OpenSubreport.Database.AddADOCommand dbConn, dbCmdSubReport
    
    With rptPelayananPerObatAlkes
        .Subreport1_usSubRow3.SetUnboundFieldSource ("{ado.KomponenUnit}")
        .Subreport1_usSubCol1.SetUnboundFieldSource ("{ado.KomponenTarif}")
        .Subreport1_ucSubBiaya.SetUnboundFieldSource ("{ado.TotalBayar}")
    End With
    
    
    CRViewer1.ReportSource = rptPelayananPerObatAlkes
    With CRViewer1
        .EnableGroupTree = False
        .ViewReport
        .Zoom 1
    End With
    Screen.MousePointer = vbDefault
    
    Set dbcmd = Nothing
End Sub

Private Sub Form_Resize()
    With CRViewer1
        .Top = 0
        .Left = 0
        .Height = ScaleHeight
        .Width = ScaleWidth
    End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetakPelayananPerObatAlkes_Ruangan = Nothing
End Sub
