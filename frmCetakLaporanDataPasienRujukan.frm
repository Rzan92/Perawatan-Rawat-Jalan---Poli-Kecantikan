VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakLaporanDataPasienRujukan 
   Caption         =   "Medifirst2000 - LaporanDataPasienRujukan"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmCetakLaporanDataPasienRujukan.frx":0000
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
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "frmCetakLaporanDataPasienRujukan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rptLaporanPendapatanRuangan As cr_cetak_DataPasienRujukan
Dim NilaiA As String

Private Sub Form_Load()

    Me.WindowState = 2
    Screen.MousePointer = vbHourglass
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn
    Set rptLaporanPendapatanRuangan = New cr_cetak_DataPasienRujukan
    Me.Caption = "Medifirst2000 - Cetak  Laporan Jumlah Pelayanan "

    dbcmd.CommandText = strSQL
    dbcmd.CommandType = adCmdText
    With rptLaporanPendapatanRuangan
        .Database.AddADOCommand dbConn, dbcmd
        .txtNamaRs.SetText strNNamaRS
        .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
        .txtEmail.SetText strWebsite & ", " & strEmail

        .TxtPriode.SetText Format(mdTglAwal, "MMMM YYYY")
'StatusPasien, NamaRuangan, NamaLengkap, umum, bpjs, Jamkesda, TglMasuk
       
        .usRuangan.SetUnboundFieldSource ("{ado.NamaRuangan}")
        
        .usdokter.SetUnboundFieldSource ("{ado.NamaDiagnosa}")
        
'        .a.SetUnboundFieldSource ("{ado.StatusPasien}")
'        .unQty.SetUnboundFieldSource ("{ado.TglMasuk}")
        .uNumumB.SetUnboundFieldSource ("{ado.DatangSendiri}")
        .unUmumL.SetUnboundFieldSource ("{ado.Puskesmas}")
        .unAskesB.SetUnboundFieldSource ("{ado.RSLain}")
        .unAskesL.SetUnboundFieldSource ("{ado.DRSwasta}")
        .unKontrakB.SetUnboundFieldSource ("{ado. Kota}")
        .unKontrakL.SetUnboundFieldSource ("{ado.Kab}")
        .unIn.SetUnboundFieldSource ("{ado.Intern}")
        .unLain.SetUnboundFieldSource ("{ado.Lain_lain}")
        
        .unKet.SetUnboundFieldSource ("{ado.Keterangan}")
        .txtNamaP.SetText strNmPegawai
        strSQL10 = "select isNull(nip,'-') as nip from datacurrentpegawai where Idpegawai= '" & strIDPegawai & "'"
          Call msubRecFO(rs, strSQL10)
        .txtNip.SetText rs(0).Value
        settingreport rptLaporanPendapatanRuangan, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
'NoPendaftaran, NoCM, NamaPasien, Kelas, NamaPenjamin, NamaRuangan, NamaPelayanan
    End With
'NamaRuangan, Film, Reagen, BHP, JP, JS, JOP, JPRWT, JV, JVJk, JVLJk, TOTAL, JmlPelayanan, Lain_Lain, JPlg, JA, JAk
    CRViewer1.ReportSource = rptLaporanPendapatanRuangan

    If vLaporan = "Print" Then
        rptLaporanPendapatanRuangan.PrintOut False
        Unload Me
    Else
        With CRViewer1
            .EnableGroupTree = False
            .ViewReport
            .Zoom 100
        End With
    End If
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
    Set frmCetakLaporanDataPasienRujukan = Nothing
End Sub
