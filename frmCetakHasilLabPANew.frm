VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakHasilLabPANew 
   Caption         =   "crhasilrad"
   ClientHeight    =   7305
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   6870
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   7305
   ScaleWidth      =   6870
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7005
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5805
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   0   'False
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   0   'False
      EnableDrillDown =   0   'False
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   -1  'True
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   -1  'True
      EnableHelpButton=   -1  'True
   End
End
Attribute VB_Name = "frmCetakHasilLabPANew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Dim Report As New crHasilLabPANew

'Private Sub Form_Load()
Public Sub cetakLangsung()
    Dim strNamaNamaDiagnosa As String
    Set frmCetakHasilLabPA = Nothing
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2

    Dim adocomd As New ADODB.Command
    adocomd.ActiveConnection = dbConn
    strSQL = "SELECT distinct NoLabPA, NoPendaftaran, TglPendaftaran, TglHasil, NoSJP, NoCM, NamaPasien, Umur, JK, Alamat, RujukanAsal, NamaRujukanAsal, NamaPerujuk, NamaPenjamin, Makroskopis, Mikroskopis, Kesimpulan, Anjuran, Catatan, DokterPenanggungJawab, NoLaboratorium, JenisPasien, NIP, Diagnosa, KeteranganPengambilan, Lokasi, CaraPengambilanBahan,NamaUser FROM  V_HasilLaboratoriumPA WHERE (NoLaboratorium = '" & mstrNoHasilLab & "') AND (NOT (Diagnosa IS NULL))"
    Call msubRecFO(rs, strSQL)
    If rs.RecordCount < 1 Then
        MsgBox "Hasil lab belum ada", vbInformation
        Screen.MousePointer = vbNormal
        Unload Me
        Exit Sub
    End If
    
    adocomd.CommandText = strSQL
    adocomd.CommandType = adCmdText
    Report.Database.AddADOCommand dbConn, adocomd

    With Report
        .NoLab.SetUnboundFieldSource ("{ado.NoLabPA}")
        .NoPendaftaran.SetUnboundFieldSource ("{ado.NoPendaftaran}")
        .NoCM.SetUnboundFieldSource ("{ado.NoCM}")
        .udTglPendaftaran.SetUnboundFieldSource ("{ado.TglPendaftaran}")

        .NamaPasien.SetUnboundFieldSource ("{ado.NamaPasien}")
        .Umur.SetUnboundFieldSource ("{ado.Umur}")
        .usJK.SetUnboundFieldSource ("{ado.JK}")
        .usAlamat.SetUnboundFieldSource ("{ado.Alamat}")

        .usNoSJP.SetUnboundFieldSource ("{ado.NoSJP}")
        .usPenjamin.SetUnboundFieldSource ("{ado.JenisPasien}")
        .usPerusahaanPenjamin.SetUnboundFieldSource ("{ado.NamaPenjamin}")

        .RuangPerujuk.SetUnboundFieldSource ("{ado.NamaRujukanAsal}")
        .AsalPerujuk.SetUnboundFieldSource ("{ado.RujukanAsal}")
        .usDokterPerujuk.SetUnboundFieldSource ("{ado.NamaPerujuk}")


        .udTglHasil.SetUnboundFieldSource ("{ado.TglHasil}")
        
        .txtAnjuran.SetText rs("Anjuran")
        .txtCaraPengambilanBahan.SetText rs("CaraPengambilanBahan")
        .txtCatatan.SetText rs("Catatan")
        .txtDiagnosaKlinis.SetText rs("Diagnosa")
        .txtKesimpulan.SetText rs("Kesimpulan")
        .txtNamaUser.SetText rs("NamaUser")
        
        If IsNull(rs("KeteranganPengambilan")) = False Then
            .txtKeterangan.SetText rs("KeteranganPengambilan")
        Else
            .txtKeterangan.SetText ""
        End If
        
        .txtLokasi.SetText rs("Lokasi")
        .txtMakroskopis.SetText rs("Makroskopis")
        .txtMikroskopis.SetText rs("Mikroskopis")
        .txtNIP.SetText IIf(IsNull(rs("NIP")), "", rs("NIP"))
        .txtDokterPenanggungJawab.SetText rs("DokterPenanggungJawab")
        
        If Left(rs("NoLabPA"), 1) = "S" Then
            .txtJenisPemeriksaan.SetText "Sitologi"
        Else
            .txtJenisPemeriksaan.SetText "Histopatologi"
        End If
        
        .Text1.SetText strNNamaRS
        .Text2.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & " Telp. " & strNTeleponRS
        .Text3.SetText strWebsite & ", " & strEmail
        .Text300.SetText "INSTALASI LABORATORIUM ANATOMI"
        .SelectPrinter sDriver, sPrinter, vbNull
        settingreport Report, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
    End With
    Screen.MousePointer = vbHourglass
    
    
    
    If vLaporan = "view" Then
       
        With CRViewer1
            .ReportSource = Report
            .ViewReport
            .Zoom 1
        End With
        Screen.MousePointer = vbDefault
    Else

        Dim tempPrint1 As String
        Dim strDeviceName As String
        Dim strDriverName As String
        Dim strPort As String
        Dim p As Printer
        Dim Posisi, Z, Urutan As Integer
        
        Dim sPrinter1 As String
            
            sPrinter1 = GetStringValue("HKEY_CURRENT_USER\Software\Medifirst2000\Medifirst2000", "Printer5")
            
                Urutan = 0
                For Z = 1 To Len(sPrinter1)
                    If Mid(sPrinter1, Z, 1) = ";" Then
                        Urutan = Urutan + 1
                        Posisi = Z
                        ReDim Preserve arrPrinter(Urutan)
                        arrPrinter(Urutan).intUrutan = Urutan
                        arrPrinter(Urutan).intPosisi = Posisi
                        If Urutan = 1 Then
                            arrPrinter(Urutan).strNamaPrinter = Mid(sPrinter1, 1, Z - 1)
                        Else
                            arrPrinter(Urutan).strNamaPrinter = Mid(sPrinter1, arrPrinter(Urutan - 1).intPosisi + 1, Z - arrPrinter(Urutan - 1).intPosisi - 1)
                        End If
                     
                     
                    For Each p In Printers
                            strDeviceName = arrPrinter(Urutan).strNamaPrinter
                            strDriverName = p.DriverName
                            strPort = p.Port
                
                            Report.SelectPrinter strDriverName, strDeviceName, strPort
                            Report.PrintOut False
                            Screen.MousePointer = vbDefault
        
                    Exit For
                    
                    Next
                End If
            Next Z
      Unload Me
    End If
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Resize()
    CRViewer1.Top = 0
    CRViewer1.Left = 0
    CRViewer1.Height = ScaleHeight
    CRViewer1.Width = ScaleWidth

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetakHasilLabPANew = Nothing
End Sub

