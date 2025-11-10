VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakLaporanKomp 
   Caption         =   "Medifirst2000 - Laporan"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6630
   Icon            =   "frmCetakLaporanKomp.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   6630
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
Attribute VB_Name = "frmCetakLaporanKomp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rptPenerimaanKasirNonPerda As New crPKKompPerda
Dim rptPenerimaanKasirPerda As New crPKKompPerda

Private Sub Form_Load()
    Me.WindowState = 2
    Screen.MousePointer = vbHourglass
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn

    Select Case mstrLaporan
    Case "PenerimaanKasirNonPerda"
        Me.Caption = "Medifirst2000 - Laporan Pendapatan Ruangan Non Perda"
        Select Case frmRekapLaporanKomp.dcPeriode.BoundText
            Case "01" 'per hari
                strSQL = "SELECT [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk) AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponenNonPerda " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk), JenisPasien, [Komponen Tarif]"
            Case "02" 'per bulan
                strSQL = "SELECT [Ruang Pelayanan], (cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar))AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponenNonPerda " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar), JenisPasien, [Komponen Tarif]"
            Case "03" 'per tahun
                strSQL = "SELECT [Ruang Pelayanan], YEAR(TglStruk) AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponenNonPerda " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], YEAR(TglStruk), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], YEAR(TglStruk), JenisPasien, [Komponen Tarif]"
            Case "04" 'per periode
                strSQL = "SELECT [Ruang Pelayanan], '-' AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponenNonPerda " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], JenisPasien, [Komponen Tarif]"
            Case Else
                Unload Me
                Exit Sub
        End Select
        
        dbcmd.CommandText = strSQL
        dbcmd.CommandType = adCmdText
        With rptPenerimaanKasirNonPerda
            .Database.AddADOCommand dbConn, dbcmd
            .txtNamaRS.SetText strNNamaRS
            .txtAlamat.SetText strNAlamatRS
            .txtAlamat2.SetText strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
            .txtPeriode.SetText Format(frmRekapLaporanKomp.dtpAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmRekapLaporanKomp.dtpAkhir.Value, "dd MMMM yyyy")
            .txtKota.SetText strNKotaRS
            .txtKasir.SetText strNmPegawai
            .txtJudul.SetText "Laporan Pendapatan Ruangan"
            
            .usPeriode.SetUnboundFieldSource ("{ado.Alias}")
            
            .usKelPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
'            .usPenjamin.SetUnboundFieldSource ("{ado.Penjamin}")
            .usRuangan.SetUnboundFieldSource ("{ado.Ruang Pelayanan}")
            .usKomponenTarif.SetUnboundFieldSource ("{ado.Komponen Tarif}")
            .ucBiaya.SetUnboundFieldSource ("{ado.Total}")
            .ucBayar.SetUnboundFieldSource ("{ado.JmlBayar}")
            .ucPiutang.SetUnboundFieldSource ("{ado.Piutang}")
            .ucTanggunganRS.SetUnboundFieldSource ("{ado.TanggunganRS}")
            .ucPembebasan.SetUnboundFieldSource ("{ado.Pembebasan}")
            .ucSisaTagihan.SetUnboundFieldSource ("{ado.SisaTagihan}")
        End With
        settingreport rptPenerimaanKasirNonPerda, sPrinter, sDriver, sUkuranKertas, sDuplex, crLandscape
        CRViewer1.ReportSource = rptPenerimaanKasirNonPerda
        
    Case "PenerimaanKasirPerda"
        Me.Caption = "Medifirst2000 - Laporan Pendapatan Ruangan Perda"
        Select Case frmRekapLaporanKomp.dcPeriode.BoundText
            Case "01" 'per hari
                strSQL = "SELECT [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk) AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponen " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " AND (KdKomponen IN ('01','02','03'))" & _
                    " GROUP BY [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk), JenisPasien, [Komponen Tarif]"
            Case "02" 'per bulan
                strSQL = "SELECT [Ruang Pelayanan], (cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar))AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponen " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " AND (KdKomponen IN ('01','02','03'))" & _
                    " GROUP BY [Ruang Pelayanan], cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar), JenisPasien, [Komponen Tarif]"
            Case "03" 'per tahun
                strSQL = "SELECT [Ruang Pelayanan], YEAR(TglStruk) AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponen " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " AND (KdKomponen IN ('01','02','03'))" & _
                    " GROUP BY [Ruang Pelayanan], YEAR(TglStruk), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], YEAR(TglStruk), JenisPasien, [Komponen Tarif]"
            Case "04" 'per periode
                strSQL = "SELECT [Ruang Pelayanan], '-' AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSPerKomponen " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " AND (KdKomponen IN ('01','02','03'))" & _
                    " GROUP BY [Ruang Pelayanan], JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], JenisPasien, [Komponen Tarif]"
            Case Else
                Unload Me
                Exit Sub
        End Select
        dbcmd.CommandText = strSQL
        dbcmd.CommandType = adCmdText
        With rptPenerimaanKasirPerda
            .Database.AddADOCommand dbConn, dbcmd
            .txtNamaRS.SetText strNNamaRS
            .txtAlamat.SetText strNAlamatRS
            .txtAlamat2.SetText strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
            .txtPeriode.SetText Format(frmRekapLaporanKomp.dtpAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmRekapLaporanKomp.dtpAkhir.Value, "dd MMMM yyyy")
            .txtKota.SetText strNKotaRS
            .txtKasir.SetText strNmPegawai
            .txtJudul.SetText "Laporan Pendapatan Ruangan"
            
            .usPeriode.SetUnboundFieldSource ("{ado.Alias}")
            
            .usKelPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
'            .usPenjamin.SetUnboundFieldSource ("{ado.Penjamin}")
            .usRuangan.SetUnboundFieldSource ("{ado.Ruang Pelayanan}")
            .usKomponenTarif.SetUnboundFieldSource ("{ado.Komponen Tarif}")
            .ucBiaya.SetUnboundFieldSource ("{ado.Total}")
            .ucBayar.SetUnboundFieldSource ("{ado.JmlBayar}")
            .ucPiutang.SetUnboundFieldSource ("{ado.Piutang}")
            .ucTanggunganRS.SetUnboundFieldSource ("{ado.TanggunganRS}")
            .ucPembebasan.SetUnboundFieldSource ("{ado.Pembebasan}")
            .ucSisaTagihan.SetUnboundFieldSource ("{ado.SisaTagihan}")
        End With
        settingreport rptPenerimaanKasirPerda, sPrinter, sDriver, sUkuranKertas, sDuplex, crLandscape
        CRViewer1.ReportSource = rptPenerimaanKasirPerda
        
    Case "PenerimaanKasirTotal"
        Me.Caption = "Medifirst2000 - Laporan Total Pendapatan Ruangan"
        Select Case frmRekapLaporanKomp.dcPeriode.BoundText
            Case "01" 'per hari
                strSQL = "SELECT [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk) AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSTotal " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], dbo.S_AmbilTanggal(TglStruk), JenisPasien, [Komponen Tarif]"
            Case "02" 'per bulan
                strSQL = "SELECT [Ruang Pelayanan], (cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar))AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSTotal " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], cast(dbo.UbahBulan(MONTH(TglStruk)) as varchar) + '/' + cast(year(TglStruk) as varchar), JenisPasien, [Komponen Tarif]"
            Case "03" 'per tahun
                strSQL = "SELECT [Ruang Pelayanan], YEAR(TglStruk) AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSTotal " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], YEAR(TglStruk), JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], YEAR(TglStruk), JenisPasien, [Komponen Tarif]"
            Case "04" 'per periode
                strSQL = "SELECT [Ruang Pelayanan],'-'  AS Alias, JenisPasien, [Komponen Tarif], SUM(Total) AS Total, SUM(JmlBayar) AS JmlBayar, SUM(Piutang)  AS Piutang, SUM(TanggunganRS) AS TanggunganRS, SUM(Pembebasan) AS Pembebasan, SUM(SisaTagihan) AS SisaTagihan " & _
                    " From  V_RekapPendapatanRSTotal " & _
                    " WHERE TglStruk BETWEEN '" & Format(mdTglAwal, "yyyy/MM/dd 00:00:00") & "' AND '" & Format(mdTglAkhir, "yyyy/MM/dd 23:59:59") & "' AND kdruangan = '" & mstrKdRuangan & "'" & _
                    " GROUP BY [Ruang Pelayanan], JenisPasien, [Komponen Tarif] " & _
                    " ORDER BY [Ruang Pelayanan], JenisPasien, [Komponen Tarif]"
            Case Else
                Unload Me
                Exit Sub
        End Select
        dbcmd.CommandText = strSQL
        dbcmd.CommandType = adCmdText
        With rptPenerimaanKasirPerda
            .Database.AddADOCommand dbConn, dbcmd
            .txtNamaRS.SetText strNNamaRS
            .txtAlamat.SetText strNAlamatRS
            .txtAlamat2.SetText strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
            .txtPeriode.SetText Format(frmRekapLaporanKomp.dtpAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmRekapLaporanKomp.dtpAkhir.Value, "dd MMMM yyyy")
            .txtKota.SetText strNKotaRS
            .txtKasir.SetText strNmPegawai
            .txtJudul.SetText "Laporan Total Pendapatan Ruangan"
            
            .usPeriode.SetUnboundFieldSource ("{ado.Alias}")
            
            .usKelPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
'            .usPenjamin.SetUnboundFieldSource ("{ado.Penjamin}")
            .usRuangan.SetUnboundFieldSource ("{ado.Ruang Pelayanan}")
            .usKomponenTarif.SetUnboundFieldSource ("{ado.Komponen Tarif}")
            .ucBiaya.SetUnboundFieldSource ("{ado.Total}")
            .ucBayar.SetUnboundFieldSource ("{ado.JmlBayar}")
            .ucPiutang.SetUnboundFieldSource ("{ado.Piutang}")
            .ucTanggunganRS.SetUnboundFieldSource ("{ado.TanggunganRS}")
            .ucPembebasan.SetUnboundFieldSource ("{ado.Pembebasan}")
            .ucSisaTagihan.SetUnboundFieldSource ("{ado.SisaTagihan}")
        End With
        settingreport rptPenerimaanKasirPerda, sPrinter, sDriver, sUkuranKertas, sDuplex, crLandscape
        CRViewer1.ReportSource = rptPenerimaanKasirPerda
    
    End Select
    
    With CRViewer1
        .EnableGroupTree = False
        .ViewReport
        .Zoom 1
    End With
    Screen.MousePointer = vbDefault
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
    Set frmCetakLaporanKomp = Nothing
End Sub
