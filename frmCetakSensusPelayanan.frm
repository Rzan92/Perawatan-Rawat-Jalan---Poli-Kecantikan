VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakSensusPelayanan 
   Caption         =   "Medifirst2000 - Laporan"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmCetakSensusPelayanan.frx":0000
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
Attribute VB_Name = "frmCetakSensusPelayanan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rptSensusPelayanan As crSensusPelayanan

Private Sub Form_Load()
    Me.WindowState = 2
    Screen.MousePointer = vbHourglass
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn
    
    Me.Caption = "Medifirst2000 - Cetak Laporan Sensus Pelayanan"
    Set rptSensusPelayanan = New crSensusPelayanan
    
    'sqlnya dari frmdaftar
    dbcmd.CommandText = strSQL
    dbcmd.CommandType = adCmdText
    With rptSensusPelayanan
        .Database.AddADOCommand dbConn, dbcmd
        .txtNamaRS.SetText strNNamaRS
        .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
        .txtAlamat2.SetText strWebsite & ", " & strEmail
        .txtPeriode.SetText Format(mdTglAwal, "dd MMMM yyyy HH:mm") & " s/d " & Format(mdTglAkhir, "dd MMMM yyyy HH:mm")
        .txtPeriodeFooter.SetText "Periode : " & Format(mdTglAwal, "dd MMMM yyyy HH:mm") & " s/d " & Format(mdTglAkhir, "dd MMMM yyyy HH:mm")
        .Text1.SetText .Text1.Text
        
        'jenis kelas pav atau non pav
            .usJenisKasir.SetUnboundFieldSource ("{ado.JenisKelas}")
        'group by berdasarkan opt yang dipilih
        If frmDaftarSensusPelayanan.optJenisPasien.Value = True Then
            .usJenisPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
            .txtJenisPasien.SetText "Jenis Pasien"
            .txtkriteria.SetText "Jenis Pasien"
        ElseIf frmDaftarSensusPelayanan.optInstalasiAwal.Value = True Then
            .usJenisPasien.SetUnboundFieldSource ("{ado.InstalasiAsal}")
            .txtJenisPasien.SetText "Instalasi Asal"
            .txtkriteria.SetText "Instalasi Asal"
        End If
        .txtRuangan.SetText mstrNamaRuangan
        .usKelasPelayanan.SetUnboundFieldSource ("{ado.JenisKelas}")
        .UsPenjamin.SetUnboundFieldSource ("{ado.Penjamin}")
        .usRuangan.SetUnboundFieldSource ("{ado.RuanganAsal}")
        .usKomponenUnit.SetUnboundFieldSource ("{ado.NamaPelayanan}")
        .ucBayar.SetUnboundFieldSource ("{ado.TotalBayar}")
        .unJumlah.SetUnboundFieldSource ("{ado.Jumlah}")
        .usKomponenTarif.SetUnboundFieldSource ("{ado.KomponenTarif}")
         If sUkuranKertas = "" Then
         sUkuranKertas = "5"
         sOrientasKertas = "2"
         sDuplex = "0"
         End If
         
         settingreport rptSensusPelayanan, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
        End With
    
    CRViewer1.ReportSource = rptSensusPelayanan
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
    Set frmCetakSensusPelayanan = Nothing
End Sub

