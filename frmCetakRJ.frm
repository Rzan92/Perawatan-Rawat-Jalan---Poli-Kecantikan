VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakRJ 
   Caption         =   "CETAK"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmCetakRJ.frx":0000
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
Attribute VB_Name = "frmCetakRJ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim ReportBkRegRJ As New cr_BukuRegisterPasienRJ
Dim ReportPasienBJnsRJ As New cr_PasienBJnsRJ
Dim ReportPasienBStatusRJ As New cr_PasienBStatusRJ
Dim ReportRekPasienPerDokter As New crRekPasienPerDokter
Dim ReportRekDiagnosaPasien As New cr_RekDiagnosaPasien

Private Sub Form_Load()
Select Case strCetak
'Case "BkRegRJ"
'    LapBkRegRJ
Case "PasienBJnsRJ"
    LapPasienBJnsRJ
Case "PasienBStatusRJ"
    LapPasienBStatusRJ
Case "RekPasienPerDokter"
    LapRekPasienPerDokter
Case "RekDiagnosaPasien"
    LapRekDiagnosaPasien
End Select
End Sub

Private Sub Form_Resize()
CRViewer1.Top = 0
CRViewer1.Left = 0
CRViewer1.Height = ScaleHeight
CRViewer1.Width = ScaleWidth
End Sub

'Private Sub LapBkRegRJ()
'
'Dim adocomd As New ADODB.Command
'Call openConnection
'   adocomd.ActiveConnection = dbConn
'
'   adocomd.CommandText = "select * from V_BukuRegisterPasienRJ " _
'                        & "WHERE TglMasuk BETWEEN ('" _
'                        & Format(frmLaporanRJ.DTPickerAwal, "yyyy/mm/dd 00:00:00") & "') AND ('" _
'                        & Format(frmLaporanRJ.DTPickerAkhir, "yyyy/mm/dd 23:59:59") & "')" _
'                        & "AND (KdRuangan = '" & strNKdRuangan & "')"
'
'   adocomd.CommandType = adCmdText
'   ReportBkRegRJ.Database.AddADOCommand dbConn, adocomd
'
'Dim tanggal As String
'Dim laporan As String
'
'If Format(frmLaporanRJ.DTPickerAwal.Value, "dd/mm/yyyy") = Format(frmLaporanRJ.DTPickerAkhir.Value, "dd/mm/yyyy") Then
'    tanggal = "Tanggal : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") '& " S/d " & Format(frmLaporanPembelian.DTPickerAkhir.Value, "yyyy/mm/dd")
'    Else
'    tanggal = "Periode : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmLaporanRJ.DTPickerAkhir.Value, "dd MMMM yyyy")
'End If
'
'With ReportBkRegRJ
'    .Text1.SetText strNNamaRS & " " & strkelasRS & " " & strketkelasRS
'    .Text2.SetText "KABUPATEN " & strNKotaRS
'    .Text3.SetText strNAlamatRS & " " & "Telp." & " " & strNTeleponRS
'    .txttanggal.SetText tanggal
'    .txtRuangan.SetText strNNamaRuangan
'    .usNoReg.SetUnboundFieldSource ("{ado.NoRegister}")
'    .usnocm.SetUnboundFieldSource ("{ado.NoCM}")
'    .udTglMasuk.SetUnboundFieldSource ("{ado.TglMasuk}")
'    .usNamaLengkap.SetUnboundFieldSource ("{ado.NamaPasien}")
'    .usjeniskelamin.SetUnboundFieldSource ("{ado.JK}")
'    .usAlamat.SetUnboundFieldSource ("{ado.Alamat}")
'    .usPekerjaan.SetUnboundFieldSource ("{ado.Pekerjaan}")
'    .usStatus.SetUnboundFieldSource ("{ado.StatusPasien}")
'    .usjenispasien.SetUnboundFieldSource ("{ado.JenisPasien}")
'    '.Text9.SetText NamaPegawai
'    .SelectPrinter sDriver, sPrinter, vbNull
'    settingreport ReportBkRegRJ, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
'End With
'
'Screen.MousePointer = vbHourglass
'With CRViewer1
'        .ReportSource = ReportBkRegRJ
'        .ViewReport
'        .Zoom 1
'End With
'Screen.MousePointer = vbDefault
'
'End Sub

Private Sub LapPasienBJnsRJ()

Dim adocomd As New ADODB.Command
Call openConnection
   adocomd.ActiveConnection = dbConn

   adocomd.CommandText = "select JenisPasien, SUM(JmlPasienPria) AS JmlPasienPria, SUM(JmlPasienWanita) AS JmlPasienWanita, SUM(Total) AS Total From dbo.V_RekapitulasiPasienBJenis" _
                         & " WHERE (TglPendaftaran BETWEEN  '" & Format(frmLaporanRJ.DTPickerAwal, "yyyy/mm/dd 00:00:00") & "' AND '" & Format(frmLaporanRJ.DTPickerAkhir, "yyyy/mm/dd 23:59:59") & "')" _
                         & "AND (KdRuangan = '" & strNKdRuangan & "') GROUP BY JenisPasien"

   adocomd.CommandType = adCmdText
   ReportPasienBJnsRJ.Database.AddADOCommand dbConn, adocomd

Dim tanggal As String
Dim laporan As String

If Format(frmLaporanRJ.DTPickerAwal.Value, "dd/mm/yyyy") = Format(frmLaporanRJ.DTPickerAkhir.Value, "dd/mm/yyyy") Then
    tanggal = "Tanggal : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") '& " S/d " & Format(frmLaporanPembelian.DTPickerAkhir.Value, "yyyy/mm/dd")
    Else
    tanggal = "Periode : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmLaporanRJ.DTPickerAkhir.Value, "dd MMMM yyyy")
End If

With ReportPasienBJnsRJ
    .Text1.SetText strNNamaRS & " " & strkelasRS & " " & strketkelasRS
    .Text2.SetText "KABUPATEN " & strNKotaRS
    .Text3.SetText strNAlamatRS & " " & "Telp." & " " & strNTeleponRS
    .txtTanggal.SetText tanggal
    .txtRuangan.SetText strNNamaRuangan
    .usJnsPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
    .unJmlPria.SetUnboundFieldSource ("{ado.JmlPasienPria}")
    .unJmlWanita.SetUnboundFieldSource ("{ado.JmlPasienWanita}")
    .unTotal.SetUnboundFieldSource ("{ado.Total}")
    '.Text9.SetText NamaPegawai
    .SelectPrinter sDriver, sPrinter, vbNull
    settingreport ReportPasienBJnsRJ, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
End With

Screen.MousePointer = vbHourglass
With CRViewer1
        .ReportSource = ReportPasienBJnsRJ
        .ViewReport
        .Zoom 1
End With
Screen.MousePointer = vbDefault

End Sub

Private Sub LapPasienBStatusRJ()

Dim adocomd As New ADODB.Command
Call openConnection
   adocomd.ActiveConnection = dbConn

   adocomd.CommandText = "select StatusPasien, SUM(JmlPasienPria) AS JmlPasienPria, SUM(JmlPasienWanita) AS JmlPasienWanita, SUM(Total) AS Total" _
                    & " From dbo.V_RekapitulasiPasienBStatus" _
                    & " Where (TglPendaftaran BETWEEN  '" & Format(frmLaporanRJ.DTPickerAwal, "yyyy/mm/dd 00:00:00") & "' AND '" & Format(frmLaporanRJ.DTPickerAkhir, "yyyy/mm/dd 23:59:59") & "')" _
                    & " AND (KdRuangan = '" & strNKdRuangan & "') GROUP BY StatusPasien"

   adocomd.CommandType = adCmdText
   ReportPasienBStatusRJ.Database.AddADOCommand dbConn, adocomd

Dim tanggal As String
Dim laporan As String

If Format(frmLaporanRJ.DTPickerAwal.Value, "dd/mm/yyyy") = Format(frmLaporanRJ.DTPickerAkhir.Value, "dd/mm/yyyy") Then
    tanggal = "Tanggal : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") '& " S/d " & Format(frmLaporanPembelian.DTPickerAkhir.Value, "yyyy/mm/dd")
    Else
    tanggal = "Periode : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmLaporanRJ.DTPickerAkhir.Value, "dd MMMM yyyy")
End If

With ReportPasienBStatusRJ
    .Text1.SetText strNNamaRS & " " & strkelasRS & " " & strketkelasRS
    .Text2.SetText "KABUPATEN " & strNKotaRS
    .Text3.SetText strNAlamatRS & " " & "Telp." & " " & strNTeleponRS
    .txtTanggal.SetText tanggal
    .txtRuangan.SetText strNNamaRuangan
    .usStatusPasien.SetUnboundFieldSource ("{ado.StatusPasien}")
    .unJmlPria.SetUnboundFieldSource ("{ado.JmlPasienPria}")
    .unJmlWanita.SetUnboundFieldSource ("{ado.JmlPasienWanita}")
    .unTotal.SetUnboundFieldSource ("{ado.Total}")
    '.Text9.SetText NamaPegawai
    .SelectPrinter sDriver, sPrinter, vbNull
    settingreport ReportPasienBStatusRJ, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
End With

Screen.MousePointer = vbHourglass
With CRViewer1
        .ReportSource = ReportPasienBStatusRJ
        .ViewReport
        .Zoom 1
End With
Screen.MousePointer = vbDefault

End Sub

Private Sub LapRekPasienPerDokter()

Dim adocomd As New ADODB.Command
Call openConnection
   adocomd.ActiveConnection = dbConn

   adocomd.CommandText = "select * from V_RekapitulasiJmlPasienPerDokter" _
                        & " WHERE TglPelayanan BETWEEN ('" _
                        & Format(frmLaporanRJ.DTPickerAwal, "yyyy/mm/dd 00:00:00") & "') AND ('" _
                        & Format(frmLaporanRJ.DTPickerAkhir, "yyyy/mm/dd 23:59:59") & "') " _
                        & " AND (KdRuangan = '" & strNKdRuangan & "')"


   adocomd.CommandType = adCmdText
   ReportRekPasienPerDokter.Database.AddADOCommand dbConn, adocomd

Dim tanggal As String
Dim laporan As String

If Format(frmLaporanRJ.DTPickerAwal.Value, "dd/mm/yyyy") = Format(frmLaporanRJ.DTPickerAkhir.Value, "dd/mm/yyyy") Then
    tanggal = "Tanggal : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") '& " S/d " & Format(frmLaporanPembelian.DTPickerAkhir.Value, "yyyy/mm/dd")
    Else
    tanggal = "Periode : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmLaporanRJ.DTPickerAkhir.Value, "dd MMMM yyyy")
End If

With ReportRekPasienPerDokter
    .Text1.SetText strNNamaRS & " " & strkelasRS & " " & strketkelasRS
    .Text2.SetText "KABUPATEN " & strNKotaRS
    .Text3.SetText strNAlamatRS & " " & "Telp." & " " & strNTeleponRS
    .txtTanggal.SetText tanggal
    .txtRuangan.SetText strNNamaRuangan
    .usNamaDokter.SetUnboundFieldSource ("{ado.Dokter}")
    .usJnsPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
    .unJmlPria.SetUnboundFieldSource ("{ado.JmlPasienPria}")
    .unJmlWanita.SetUnboundFieldSource ("{ado.JmlPasienWanita}")
    .unTotal.SetUnboundFieldSource ("{ado.Total}")
    '.Text9.SetText NamaPegawai
    .SelectPrinter sDriver, sPrinter, vbNull
    settingreport ReportRekPasienPerDokter, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
End With

Screen.MousePointer = vbHourglass
With CRViewer1
        .ReportSource = ReportRekPasienPerDokter
        .ViewReport
        .Zoom 1
End With
Screen.MousePointer = vbDefault

End Sub

Private Sub LapRekDiagnosaPasien()

Dim adocomd As New ADODB.Command
Call openConnection
   adocomd.ActiveConnection = dbConn

    adocomd.CommandText = "sELECT Diagnosa, StatusKasus, SUM(JmlPria) AS JmlPria, SUM(JmlWanita) AS JmlWanita, SUM(Total) AS Total From dbo.V_RekapitulasiDiagnosaPasien " _
                    & "WHERE (TglPeriksa BETWEEN '" & Format(frmLaporanRJ.DTPickerAwal, "yyyy/mm/dd 00:00:00") & "' AND '" & Format(frmLaporanRJ.DTPickerAkhir, "yyyy/mm/dd 23:59:59") & "') AND (KdRuangan = '" & strNKdRuangan & "') GROUP BY Diagnosa, StatusKasus"

   adocomd.CommandType = adCmdText
   ReportRekDiagnosaPasien.Database.AddADOCommand dbConn, adocomd

Dim tanggal As String
Dim laporan As String

If Format(frmLaporanRJ.DTPickerAwal.Value, "dd/mm/yyyy") = Format(frmLaporanRJ.DTPickerAkhir.Value, "dd/mm/yyyy") Then
    tanggal = "Tanggal : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") '& " S/d " & Format(frmLaporanPembelian.DTPickerAkhir.Value, "yyyy/mm/dd")
    Else
    tanggal = "Periode : " & " " & Format(frmLaporanRJ.DTPickerAwal.Value, "dd MMMM yyyy") & " s/d " & Format(frmLaporanRJ.DTPickerAkhir.Value, "dd MMMM yyyy")
End If

With ReportRekDiagnosaPasien
    .Text1.SetText strNNamaRS & " " & strkelasRS & " " & strketkelasRS
    .Text2.SetText "KABUPATEN " & strNKotaRS
    .Text3.SetText strNAlamatRS & " " & "Telp." & " " & strNTeleponRS
    .txtTanggal.SetText tanggal
    .txtRuangan.SetText strNNamaRuangan
    .UsDiagnosa.SetUnboundFieldSource ("{ado.Diagnosa}")
    .UsStatusKasus.SetUnboundFieldSource ("{ado.StatusKasus}")
    .unJmlPria.SetUnboundFieldSource ("{ado.JmlPria}")
    .unJmlWanita.SetUnboundFieldSource ("{ado.JmlWanita}")
    .unTotal.SetUnboundFieldSource ("{ado.Total}")
    '.Text9.SetText NamaPegawai
    .SelectPrinter sDriver, sPrinter, vbNull
    settingreport ReportRekDiagnosaPasien, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
End With

Screen.MousePointer = vbHourglass
With CRViewer1
        .ReportSource = ReportRekDiagnosaPasien
        .ViewReport
        .Zoom 1
End With
Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetakIGD = Nothing
End Sub










