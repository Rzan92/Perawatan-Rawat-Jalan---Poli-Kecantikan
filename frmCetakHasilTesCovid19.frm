VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakHasilTesCovid19 
   Caption         =   "Hasil Tes Covid-19"
   ClientHeight    =   6855
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10695
   Icon            =   "frmCetakHasilTesCovid19.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6855
   ScaleWidth      =   10695
   Begin CRVIEWERLibCtl.CRViewer crv 
      Height          =   6855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10695
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   0   'False
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   0   'False
      EnableProgressControl=   0   'False
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   0   'False
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   0   'False
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   -1  'True
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "frmCetakHasilTesCovid19"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Report_A As New crRapidTest
Dim Report_B As New crSwabTest
Dim Report_C As New crTCMTest

Public Sub RapidTest(NP As String)
On Error GoTo EnamSembilan
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2
    Call msubRecFO(rs1, "SELECT CAST(RegistrasiRJ.TglMasuk AS DATE) AS TglMasuk, Pasien.NamaLengkap, Pasien.NoIdentitas, Pasien.TempatLahir, Pasien.TglLahir, Pasien.JenisKelamin, Pasien.Alamat, Pasien.RTRW, Pasien.Kelurahan, Pasien.Kecamatan, Pasien.Kota, Pasien.Propinsi, Pasien.KodePos FROM RegistrasiRJ INNER JOIN Pasien ON RegistrasiRJ.NoCM = Pasien.NoCM WHERE NoPendaftaran = '" & NP & "'")
    With Report_A
        .txtNamaPasien.SetText rs1("NamaLengkap").Value
        .txtNIKPasien.SetText rs1("NoIdentitas").Value
        If IsNull(rs1("TempatLahir").Value) = True And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = True Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value & ", " & Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        Else
            .txtTTLPasien.SetText ""
        End If
        If rs1("JenisKelamin").Value = "L" Then
            .txtJKPasien.SetText "Laki-Laki"
        Else
            .txtJKPasien.SetText "Perempuan"
        End If
        Dim AlamatFull As String
        AlamatFull = ""
        If IsNull(rs1("Alamat").Value) = False Then
            AlamatFull = rs1("Alamat").Value & " "
        End If
        If IsNull(rs1("RTRW").Value) = False Then
            AlamatFull = AlamatFull & "RT. " & rs1("RTRW").Value & " "
        End If
        If IsNull(rs1("Kelurahan").Value) = False Then
            AlamatFull = AlamatFull & "Kel. " & rs1("Kelurahan").Value & " "
        End If
        If IsNull(rs1("Kecamatan").Value) = False Then
            AlamatFull = AlamatFull & "Kec. " & rs1("Kecamatan").Value & " "
        End If
        If IsNull(rs1("Propinsi").Value) = False Then
            AlamatFull = AlamatFull & "Prop. " & rs1("Propinsi").Value & " "
        End If
        If IsNull(rs1("KodePos").Value) = False Then
            AlamatFull = AlamatFull & " - " & rs1("KodePos").Value & " "
        End If
        .txtAlamatPasien.SetText AlamatFull
        .txtDescdanTanggal.SetText "Telah dilakukan IgM/IgG anti SARS-CoV-2 (rapid test) dengan hasil: NON-REAKTIF dan kami lampirkan hasil pemeriksaan tersebut."
    End With
    With crv
        .ReportSource = Report_A
        .ViewReport
        .Zoom 1
    End With
    Screen.MousePointer = vbDefault
Exit Sub
EnamSembilan:
    Screen.MousePointer = vbDefault
    Call msubPesanError
End Sub

Public Sub SwabTest(NP As String)
On Error GoTo EnamSembilan
    Dim LabCovidJakarta As String
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2
    Call msubRecFO(rs1, "SELECT CAST(RegistrasiRJ.TglMasuk AS DATE) AS TglMasuk, Pasien.NamaLengkap, Pasien.NoIdentitas, Pasien.TempatLahir, Pasien.TglLahir, Pasien.JenisKelamin, Pasien.Alamat, Pasien.RTRW, Pasien.Kelurahan, Pasien.Kecamatan, Pasien.Kota, Pasien.Propinsi, Pasien.KodePos FROM RegistrasiRJ INNER JOIN Pasien ON RegistrasiRJ.NoCM = Pasien.NoCM WHERE NoPendaftaran = '" & NP & "'")
    Call msubRecFO(rs2, "SELECT DataPegawai.IdPegawai AS ID, NamaLengkap AS NM, NIP FROM SettingGlobal INNER JOIN DataPegawai ON SettingGlobal.Value = DataPegawai.IdPegawai INNER JOIN DataCurrentPegawai ON DataPegawai.IdPegawai = DataCurrentPegawai.IdPegawai WHERE KdProfile = '529' AND Prefix = 'PJLaboratorium'")
    Call msubRecFO(rs5, "SELECT Value FROM SettingGlobal WHERE Prefix = 'LaboratoriumCovidJakarta'")
    LabCovidJakarta = rs5("Value").Value
    With Report_B
        .txtNamaPasien.SetText rs1("NamaLengkap").Value
        .txtNIKPasien.SetText rs1("NoIdentitas").Value
        If IsNull(rs1("TempatLahir").Value) = True And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = True Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value & ", " & Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        Else
            .txtTTLPasien.SetText ""
        End If
        If rs1("JenisKelamin").Value = "L" Then
            .txtJKPasien.SetText "Laki-Laki"
        Else
            .txtJKPasien.SetText "Perempuan"
        End If
        Dim AlamatFull As String
        AlamatFull = ""
        If IsNull(rs1("Alamat").Value) = False Then
            AlamatFull = rs1("Alamat").Value & " "
        End If
        If IsNull(rs1("RTRW").Value) = False Then
            AlamatFull = AlamatFull & "RT. " & rs1("RTRW").Value & " "
        End If
        If IsNull(rs1("Kelurahan").Value) = False Then
            AlamatFull = AlamatFull & "Kel. " & rs1("Kelurahan").Value & " "
        End If
        If IsNull(rs1("Kecamatan").Value) = False Then
            AlamatFull = AlamatFull & "Kec. " & rs1("Kecamatan").Value & " "
        End If
        If IsNull(rs1("Propinsi").Value) = False Then
            AlamatFull = AlamatFull & "Prop. " & rs1("Propinsi").Value & " "
        End If
        If IsNull(rs1("KodePos").Value) = False Then
            AlamatFull = AlamatFull & " - " & rs1("KodePos").Value & " "
        End If
        .txtAlamatPasien.SetText AlamatFull
        .txtDescdanTanggal.SetText "Telah dilakukan tindakan swab di RSUD Dr. Kanujoso Djatiwibowo Balikpapan pada tanggal " & Format(rs1("TglMasuk").Value, "dd MMMM yyyy") & " dan dikirim ke " + LabCovidJakarta + " untuk dilakukan pemeriksaan PCR SARS-CoV-2. Pada tanggal                                   didapatkan hasil:"
        .txtNamaPJLab.SetText rs2("NM").Value
        .txtNIPPJLab.SetText rs2("NIP").Value
    End With
    With crv
    
        .ReportSource = Report_B
        .ViewReport
        .Zoom 1
    End With
    Screen.MousePointer = vbDefault
Exit Sub
EnamSembilan:
    Screen.MousePointer = vbDefault
    Call msubPesanError
End Sub

Public Sub TCMTest(NP As String)
On Error GoTo EnamSembilan

    Screen.MousePointer = vbHourglass
    Me.WindowState = 2
    Call msubRecFO(rs1, "SELECT CAST(RegistrasiRJ.TglMasuk AS DATE) AS TglMasuk, Pasien.NamaLengkap, Pasien.NoIdentitas, Pasien.TempatLahir, Pasien.TglLahir, Pasien.JenisKelamin, Pasien.Alamat, Pasien.RTRW, Pasien.Kelurahan, Pasien.Kecamatan, Pasien.Kota, Pasien.Propinsi, Pasien.KodePos FROM RegistrasiRJ INNER JOIN Pasien ON RegistrasiRJ.NoCM = Pasien.NoCM WHERE NoPendaftaran = '" & NP & "'")
    Call msubRecFO(rs2, "SELECT DataPegawai.IdPegawai AS ID, NamaLengkap AS NM, NIP FROM RegistrasiRJ INNER JOIN DataPegawai ON RegistrasiRJ.IdDokter = DataPegawai.IdPegawai  INNER JOIN DataCurrentPegawai ON DataPegawai.IdPegawai = DataCurrentPegawai.IdPegawai WHERE NoPendaftaran = '" + NP + "' AND KdRuangan = '280'")


    With Report_C
        .txtNamaPasien.SetText rs1("NamaLengkap").Value
        .txtNIKPasien.SetText rs1("NoIdentitas").Value
        If IsNull(rs1("TempatLahir").Value) = True And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = True Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value & ", " & Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        Else
            .txtTTLPasien.SetText ""
        End If
        If rs1("JenisKelamin").Value = "L" Then
            .txtJKPasien.SetText "Laki-Laki"
        Else
            .txtJKPasien.SetText "Perempuan"
        End If
        Dim AlamatFull As String
        AlamatFull = ""
        If IsNull(rs1("Alamat").Value) = False Then
            AlamatFull = rs1("Alamat").Value & " "
        End If
        If IsNull(rs1("RTRW").Value) = False Then
            AlamatFull = AlamatFull & "RT. " & rs1("RTRW").Value & " "
        End If
        If IsNull(rs1("Kelurahan").Value) = False Then
            AlamatFull = AlamatFull & "Kel. " & rs1("Kelurahan").Value & " "
        End If
        If IsNull(rs1("Kecamatan").Value) = False Then
            AlamatFull = AlamatFull & "Kec. " & rs1("Kecamatan").Value & " "
        End If
        If IsNull(rs1("Propinsi").Value) = False Then
            AlamatFull = AlamatFull & "Prop. " & rs1("Propinsi").Value & " "
        End If
        If IsNull(rs1("KodePos").Value) = False Then
            AlamatFull = AlamatFull & " - " & rs1("KodePos").Value & " "
        End If
        .txtAlamatPasien.SetText AlamatFull
        .txtDescdanTanggal.SetText "Telah dilakukan pemeriksaan RT-PCR dengan menggunakan metode Tes Cepat Molekuler (TCM) pada tanggal " & Format(rs1("TglMasuk").Value, "dd MMMM yyyy") & " dan didapatkan hasil:"
        '.txtNamaPJLab.SetText rs2("NM").Value
        '.txtNIPPJLab.SetText rs2("NIP").Value
        .txtTglNow.SetText "Balikpapan, " & Format(rs1("TglMasuk").Value, "dd MMMM yyyy")
    End With
    With crv
        .ReportSource = Report_C
        .ViewReport
        .Zoom 1
    End With
    Screen.MousePointer = vbDefault
Exit Sub
EnamSembilan:
    Screen.MousePointer = vbDefault
    Call msubPesanError
End Sub

Public Sub SwabTest2(NP As String)
On Error GoTo EnamSembilan
    'Dim LabCovidJakarta As String
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2
    Call msubRecFO(rs1, "SELECT CAST(RegistrasiRJ.TglMasuk AS DATE) AS TglMasuk, Pasien.NamaLengkap, Pasien.NoIdentitas, Pasien.TempatLahir, Pasien.TglLahir, Pasien.JenisKelamin, Pasien.Alamat, Pasien.RTRW, Pasien.Kelurahan, Pasien.Kecamatan, Pasien.Kota, Pasien.Propinsi, Pasien.KodePos FROM RegistrasiRJ INNER JOIN Pasien ON RegistrasiRJ.NoCM = Pasien.NoCM WHERE NoPendaftaran = '" & NP & "'")
    Call msubRecFO(rs2, "SELECT DataPegawai.IdPegawai AS ID, NamaLengkap AS NM, NIP FROM SettingGlobal INNER JOIN DataPegawai ON SettingGlobal.Value = DataPegawai.IdPegawai INNER JOIN DataCurrentPegawai ON DataPegawai.IdPegawai = DataCurrentPegawai.IdPegawai WHERE KdProfile = '496' AND Prefix = 'PJLaboratorium'")
    'Call msubRecFO(rs5, "SELECT Value FROM SettingGlobal WHERE Prefix = 'LaboratoriumCovidJakarta'")
    'LabCovidJakarta = rs5("Value").Value
    With Report_B
        .txtNamaPasien.SetText rs1("NamaLengkap").Value
        .txtNIKPasien.SetText rs1("NoIdentitas").Value
        If IsNull(rs1("TempatLahir").Value) = True And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = True Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value
        ElseIf IsNull(rs1("TempatLahir").Value) = False And IsNull(rs1("TglLahir").Value) = False Then
            .txtTTLPasien.SetText rs1("TempatLahir").Value & ", " & Format(rs1("TglLahir").Value, "dd MMMM yyyy")
        Else
            .txtTTLPasien.SetText ""
        End If
        If rs1("JenisKelamin").Value = "L" Then
            .txtJKPasien.SetText "Laki-Laki"
        Else
            .txtJKPasien.SetText "Perempuan"
        End If
        Dim AlamatFull As String
        AlamatFull = ""
        If IsNull(rs1("Alamat").Value) = False Then
            AlamatFull = rs1("Alamat").Value & " "
        End If
        If IsNull(rs1("RTRW").Value) = False Then
            AlamatFull = AlamatFull & "RT. " & rs1("RTRW").Value & " "
        End If
        If IsNull(rs1("Kelurahan").Value) = False Then
            AlamatFull = AlamatFull & "Kel. " & rs1("Kelurahan").Value & " "
        End If
        If IsNull(rs1("Kecamatan").Value) = False Then
            AlamatFull = AlamatFull & "Kec. " & rs1("Kecamatan").Value & " "
        End If
        If IsNull(rs1("Propinsi").Value) = False Then
            AlamatFull = AlamatFull & "Prop. " & rs1("Propinsi").Value & " "
        End If
        If IsNull(rs1("KodePos").Value) = False Then
            AlamatFull = AlamatFull & " - " & rs1("KodePos").Value & " "
        End If
        .txtAlamatPasien.SetText AlamatFull
        .txtDescdanTanggal.SetText "Telah dilakukan tindakan swab di RSUD Dr. Kanujoso Djatiwibowo Balikpapan pada tanggal " & Format(rs1("TglMasuk").Value, "dd MMMM yyyy") & " dan dilakukan pemeriksaan RT-PCR SARS-CoV-2 di Laboratorium Mikrobiologi RSUD Dr.Kanujoso Djatiwibowo Balikpapan. Pada tanggal                                   didapatkan hasil:"
        .txtNamaPJLab.SetText rs2("NM").Value
        '.txtNamaPJLab.Font.Size = 10
        .txtNIPPJLab.SetText rs2("NIP").Value
        .Text18.SetText "RT-PCR SARS-CoV-2: NEGATIF"
    End With
    With crv
        .ReportSource = Report_B
        .ViewReport
        .Zoom 1
    End With
    Screen.MousePointer = vbDefault
Exit Sub
EnamSembilan:
    Screen.MousePointer = vbDefault
    Call msubPesanError
End Sub

Private Sub Form_Resize()
    crv.Top = 0
    crv.Left = 0
    crv.Height = ScaleHeight
    crv.Width = ScaleWidth
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetakHasilTesCovid19 = Nothing
End Sub

