VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakResumeMedisNew 
   Caption         =   "Medifirst2000 - Cetak Resume"
   ClientHeight    =   4410
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5865
   Icon            =   "frmCetakResumeMedisNew.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4410
   ScaleWidth      =   5865
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7005
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   5805
      DisplayGroupTree=   0   'False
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
Attribute VB_Name = "frmCetakResumeMedisNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public report6 As New crResumeMedisNew
Public alphaNumber As Integer
 
Private Sub Form_Load()
On Error GoTo pesan

    Set frmCetakResumeMedisNew = Nothing

    Call subLoadDataResume
    
    CRViewer1.ReportSource = report6
    CRViewer1.ViewReport
    CRViewer1.Zoom 1
    
    Screen.MousePointer = vbDefault

Exit Sub
pesan:
    Screen.MousePointer = vbDefault
    Set frmCetakResumeMedisNew = Nothing
End Sub

Private Sub subLoadDataResume()
On Error GoTo pesan
    
    alphaNumber = 0 'untuk penomoran judul
    
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2
    
    With report6
        .txtNamaRS.SetText strNNamaRS
        .txtAlamatRS.SetText strNAlamatRS & " " & StrConv(strNKotaRS, vbProperCase)
        .txtAlamat2.SetText "Telp. : " & strNTeleponRS & ", " & strWebsite
        
        'Identitas Pasien
        Set rs = Nothing
        strSQL = "SELECT * FROM V_DaftarPasienLamaRJnew WHERE NoPendaftaran='" & mstrNoPen & "'"
''        strSQL = "SELECT * FROM V_DaftarPasienLamaRJnew WHERE NoCM='" & mstrNoCM & "'"
        Call msubRecFO(rs, strSQL)
        
        If Not rs.EOF Then
            .txtNoCM.SetText IIf(IsNull(rs("NoCM")), "-", rs("NoCM"))
            .txtNamaPasien.SetText IIf(IsNull(rs("Nama Pasien")), "-", rs("Nama Pasien"))
            .txtTTL.SetText IIf(IsNull(rs("TempatLahir")), "-", rs("TempatLahir")) & ", " & Format(IIf(IsNull(rs("TglLahir")), "-", rs("TglLahir")), "dd mmmm yyyy")
            .txtTglMasuk.SetText Format(IIf(IsNull(rs("TglMasuk")), "-", rs("TglMasuk")), "dd mmmm yyyy")
            .txtJK.SetText IIf(IsNull(rs("JK")), "-", rs("JK"))
            .txtAlamat.SetText IIf(IsNull(rs("Alamat")), "-", rs("Alamat"))
            .txtNoPen.SetText IIf(IsNull(rs("NoPendaftaran")), "-", rs("NoPendaftaran"))
            .txtUmur.SetText IIf(IsNull(rs("Umur")), "-", rs("Umur"))
            .txtRuangan.SetText IIf(IsNull(rs("Ruangan")), "-", rs("Ruangan"))
            .Subreport23_txtDokterPemeriksa.SetText IIf(IsNull(rs("Dokter Pemeriksa")), "-", rs("Dokter Pemeriksa"))
            .Subreport23_txtTglCetak.SetText "Bandung, " & Format(Now, "dd mmmm yyyy")
            
            Set rs = Nothing
            strSQL = "SELECT * FROM V_StatusPulangRJ WHERE NoPendaftaran='" & mstrNoPen & "'"
''            strSQL = "SELECT * FROM V_StatusPulangRJ WHERE NoCM='" & mstrNoCM & "'"
            Call msubRecFO(rs, strSQL)
                If Not rs.EOF Then
                    .txtTglKeluar.SetText IIf(IsNull(rs("TglPulang")), "-", rs("TglPulang"))
                
                    .Subreport23_txtCaraPulang.SetText IIf(IsNull(rs("StatusPulang")), "-", rs("StatusPulang"))
                    .Subreport23_txtKondisiPulang.SetText IIf(IsNull(rs("KondisiPulang")), "-", rs("KondisiPulang"))
                End If
        End If
        
        'Catatan Klinis Pasien
        Dim adoKlinis As New ADODB.Command
        Set adoKlinis = New ADODB.Command
        adoKlinis.ActiveConnection = dbConn

        adoKlinis.CommandText = "SELECT * FROM V_RiwayatCatatanKlinisPasien WHERE NoPendaftaran='" & mstrNoPen & "'"
''        adoKlinis.CommandText = "SELECT * FROM V_RiwayatCatatanKlinisPasien WHERE NoCM='" & mstrNoCM & "'"
        adoKlinis.CommandType = adCmdText

        report6.Subreport7.OpenSubreport.Database.AddADOCommand dbConn, adoKlinis
        With report6
            .Subreport7_usNoPen.SetUnboundFieldSource ("{ado.NoPendaftaran}")
            .Subreport7_udtTglPeriksa.SetUnboundFieldSource ("{ado.TglPeriksa}")
            .Subreport7_usKesadaran.SetUnboundFieldSource ("{ado.Kesadaran}")
            .Subreport7_usBBTB.SetUnboundFieldSource ("{ado.BeratTinggiBadan}")
            .Subreport7_usTekananDarah.SetUnboundFieldSource ("{ado.TekananDarah}")
            .Subreport7_usPernafasan.SetUnboundFieldSource ("{ado.Pernapasan}")
            .Subreport7_usNadi.SetUnboundFieldSource ("{ado.Nadi}")
            .Subreport7_usSuhu.SetUnboundFieldSource ("{ado.Suhu}")
            .Subreport7_unGCSE.SetUnboundFieldSource ("{ado.GCSE}")
            .Subreport7_unGCSV.SetUnboundFieldSource ("{ado.GCSF}")
            .Subreport7_unGCSM.SetUnboundFieldSource ("{ado.GCSM}")
        End With
        
''        Set rs = Nothing
''''        strSQL = "SELECT * FROM V_RiwayatCatatanKlinisPasien WHERE NoPendaftaran='" & mstrNoPen & "'"
''        strSQL = "SELECT * FROM V_RiwayatCatatanKlinisPasien WHERE NoCM='" & mstrNoCM & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            .txtKesadaran.SetText IIf(IsNull(rs("Kesadaran")), "-", rs("Kesadaran"))
''            .txtTB.SetText IIf(IsNull(rs("BeratTinggiBadan")), "-", Left(rs("BeratTinggiBadan"), 3))
''            .txtBB.SetText IIf(IsNull(rs("BeratTinggiBadan")), "-", Right(rs("BeratTinggiBadan"), 3))
''            .txtTekananDarah.SetText IIf(IsNull(rs("TekananDarah")), "-", rs("TekananDarah"))
''            .txtPernafasan.SetText IIf(IsNull(rs("Pernapasan")), "-", rs("Pernapasan"))
''            .txtDenyutNadi.SetText IIf(IsNull(rs("Nadi")), "-", rs("Nadi"))
''            .txtSuhu.SetText IIf(IsNull(rs("Suhu")), "-", rs("Suhu"))
''            .txtGCSE.SetText IIf(IsNull(rs("GCSE")), "-", rs("GCSE"))
''            .txtGCSV.SetText IIf(IsNull(rs("GCSF")), "-", rs("GCSF"))
''            .txtGCSM.SetText IIf(IsNull(rs("GCSM")), "-", rs("GCSM"))
''        Else
''            .Section5.Suppress = True
''        End If
        
        'Catatan Medis Pasien
        Dim adoMedis As New ADODB.Command
        Set adoMedis = New ADODB.Command
        adoMedis.ActiveConnection = dbConn

        adoMedis.CommandText = "SELECT * FROM V_RiwayatCatatanMedisPasien_N WHERE NoPendaftaran='" & mstrNoPen & "'"
''        adoMedis.CommandText = "SELECT * FROM V_RiwayatCatatanMedisPasien_N WHERE NoCM='" & mstrNoCM & "'"
        adoMedis.CommandType = adCmdText

        report6.Subreport25.OpenSubreport.Database.AddADOCommand dbConn, adoMedis
        With report6
            .Subreport25_usNoPen.SetUnboundFieldSource ("{ado.NoPendaftaran}")
            .Subreport25_udtTglPeriksa.SetUnboundFieldSource ("{ado.TglPeriksa}")
            .Subreport25_usAlergi.SetUnboundFieldSource ("{ado.Alergi}")
            .Subreport25_usKeluhan.SetUnboundFieldSource ("{ado.KeluhanUtama}")
            .Subreport25_usPengobatan.SetUnboundFieldSource ("{ado.Pengobatan}")
            .Subreport25_usKeterangan.SetUnboundFieldSource ("{ado.Keterangan}")
            .Subreport25_usCatatanMedisKeluarga.SetUnboundFieldSource ("{ado.Catatan Medis Keluarga}")
        End With
        
''        Set rs = Nothing
''''        strSQL = "SELECT * FROM V_RiwayatCatatanMedisPasien_N WHERE NoPendaftaran='" & mstrNoPen & "'"
''        strSQL = "SELECT * FROM V_RiwayatCatatanMedisPasien_N WHERE NoCM='" & mstrNoCM & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            .txtAlergi.SetText IIf(IsNull(rs("Alergi")), "-", rs("Alergi"))
''            .txtKeluhanUtama.SetText IIf(IsNull(rs("KeluhanUtama")), "-", rs("KeluhanUtama"))
''            .txtPengobatan.SetText IIf(IsNull(rs("Pengobatan")), "-", rs("Pengobatan"))
''            .txtKetCatatanMedis.SetText IIf(IsNull(rs("Keterangan")), "-", rs("Keterangan"))
''            .txtCatatanMedisKeluarga.SetText IIf(IsNull(rs("Catatan Medis Keluarga")), "-", rs("Catatan Medis Keluarga"))
''        Else
''            .Section11.Suppress = True
''        End If
    End With
    
    'Diagnosa
    Set rs = Nothing
    strSQL = "SELECT KdDiagnosa FROM V_DaftarDiagnosaPasien WHERE NoPendaftaran='" & mstrNoPen & "'"
''    strSQL = "SELECT KdDiagnosa FROM V_DaftarDiagnosaPasien WHERE NoCM='" & mstrNoCM & "'"
    Call msubRecFO(rs, strSQL)
    
    If Not rs.EOF Then
        Dim adoDiagnosa As New ADODB.Command
        Set adoDiagnosa = New ADODB.Command
        adoDiagnosa.ActiveConnection = dbConn

        adoDiagnosa.CommandText = "SELECT NoPendaftaran, TglPeriksa, KdDiagnosa, Diagnosa, JenisDiagnosa FROM V_DaftarDiagnosaPasien " & _
                                  "WHERE NoPendaftaran='" & mstrNoPen & "' ORDER BY TglPeriksa"
''                                  "WHERE NoCM='" & mstrNoCM & "' ORDER BY TglPeriksa"
                                  
        adoDiagnosa.CommandType = adCmdText

        report6.Subreport1.OpenSubreport.Database.AddADOCommand dbConn, adoDiagnosa
        With report6
            .Subreport1_usNoPen.SetUnboundFieldSource ("{ado.NoPendaftaran}")
            .Subreport1_udtTglPeriksa.SetUnboundFieldSource ("{ado.TglPeriksa}")
            .Subreport1_usKdDiagnosa.SetUnboundFieldSource ("{ado.KdDiagnosa}")
            .Subreport1_usNamaDiagnosa.SetUnboundFieldSource ("{ado.Diagnosa}")
            .Subreport1_usJnsDiagnosa.SetUnboundFieldSource ("{ado.JenisDiagnosa}")
        End With
    Else
        report6.Section38.Suppress = True
    End If
    
    'Tindakan
    Set rs = Nothing
    strSQL = "SELECT KdPelayananRS FROM V_ResumeTindakan " & _
             "WHERE NoPendaftaran='" & mstrNoPen & "'"
''             "WHERE NoCM='" & mstrNoCM & "'"

    Call msubRecFO(rs, strSQL)
    
    If Not rs.EOF Then
        Dim adoTindakan As New ADODB.Command
        Set adoTindakan = New ADODB.Command
        adoTindakan.ActiveConnection = dbConn

        adoTindakan.CommandText = "SELECT NoPendaftaran, TglPelayanan, NamaPelayanan, SUM(JmlPelayanan) AS Jml FROM V_ResumeTindakan " & _
                              "WHERE NoPendaftaran='" & mstrNoPen & "' AND KdRuangan = '" & mstrKdRuangan & "' GROUP BY NoPendaftaran, TglPelayanan, NamaPelayanan"
''                              "WHERE NoCM='" & mstrNoCM & "' AND KdRuangan = '" & mstrKdRuangan & "' GROUP BY NoPendaftaran, TglPelayanan, NamaPelayanan"
        adoTindakan.CommandType = adCmdText

        report6.Subreport22.OpenSubreport.Database.AddADOCommand dbConn, adoTindakan
        With report6
            .Subreport22_usNoPen.SetUnboundFieldSource ("{ado.NoPendaftaran}")
            .Subreport22_udtTglPelayanan.SetUnboundFieldSource ("{ado.TglPelayanan}")
            .Subreport22_usNamaPelayanan.SetUnboundFieldSource ("{ado.NamaPelayanan}")
            .Subreport22_unJml.SetUnboundFieldSource ("{ado.Jml}")
        End With
    Else
        report6.Section30.Suppress = True
    End If
    
    'Obat-Obatan
    Set rs = Nothing
    strSQL = "SELECT KdBarang FROM V_ResumePemakaianObatAlkes " & _
             "WHERE NoPendaftaran='" & mstrNoPen & "'"
''             "WHERE NoCM='" & mstrNoCM & "'"

    Call msubRecFO(rs, strSQL)
    
    If Not rs.EOF Then
        Dim adoObat As New ADODB.Command
        Set adoObat = New ADODB.Command
        adoObat.ActiveConnection = dbConn

        adoObat.CommandText = "SELECT NoResep, TglPelayanan, NamaBarang, NamaAsal, Satuan, SUM(JmlBarang) AS JmlBarang FROM V_ResumePemakaianObatAlkes " & _
                              "WHERE NoPendaftaran='" & mstrNoPen & "' GROUP BY NoResep, NamaBarang, NamaAsal, Satuan, Tglpelayanan ORDER BY TglPelayanan"
''                              "WHERE NoCM='" & mstrNoCM & "' GROUP BY NoResep, NamaBarang, NamaAsal, Satuan, Tglpelayanan ORDER BY TglPelayanan"

        adoObat.CommandType = adCmdText

        report6.Subreport21.OpenSubreport.Database.AddADOCommand dbConn, adoObat
        With report6
            .Subreport21_usNoResep.SetUnboundFieldSource ("{ado.NoResep}")
            .Subreport21_udtTglPelayanan.SetUnboundFieldSource ("{ado.TglPelayanan}")
            .Subreport21_usNamaObat.SetUnboundFieldSource ("{ado.NamaBarang}")
            .Subreport21_usAsalBarang.SetUnboundFieldSource ("{ado.NamaAsal}")
            .Subreport21_usSatuan.SetUnboundFieldSource ("{ado.Satuan}")
            .Subreport21_unQty.SetUnboundFieldSource ("{ado.JmlBarang}")
        End With
    Else
        report6.Section9.Suppress = True
    End If
    
    'Pemeriksaan Penunjang
    'A. Laboratorium
    report6.Section32.Suppress = True 'suppress judul
    
    Set rs = Nothing
    strSQL = "SELECT NamaDetailPeriksa, Hasil, NilaiNormal, JenisPeriksa FROM V_CetakHasilLaboratoriumPK WHERE NoPendaftaran='" & mstrNoPen & "'"
''    strSQL = "SELECT NamaDetailPeriksa, Hasil, NilaiNormal, JenisPeriksa FROM V_CetakHasilLaboratoriumPK WHERE NoCM='" & mstrNoCM & "'"
    Call msubRecFO(rs, strSQL)
    
    If Not rs.EOF Then
        
        Dim adoLab As New ADODB.Command
        Set adoLab = New ADODB.Command
        adoLab.ActiveConnection = dbConn

        adoLab.CommandText = "SELECT NoLaboratorium, TglHasil, NamaDetailPeriksa, Hasil, NilaiNormal, JenisPeriksa FROM V_CetakHasilLaboratoriumPK WHERE NoPendaftaran='" & mstrNoPen & "' " & _
                             "ORDER BY NoLaboratorium, TglHasil, NoUrutJenis, NoUrutPelayanan, NoUrutDetail"
        adoLab.CommandType = adCmdText
''        adoLab.CommandText = "SELECT NoLaboratorium, TglHasil, NamaDetailPeriksa, Hasil, NilaiNormal, JenisPeriksa FROM V_CetakHasilLaboratoriumPK WHERE NoCM='" & mstrNoCM & "' " & _


        report6.Subreport4.OpenSubreport.Database.AddADOCommand dbConn, adoLab
        With report6
            .Subreport4_usNoLab.SetUnboundFieldSource ("{ado.NoLaboratorium}")
            .Subreport4_udtTglHasil.SetUnboundFieldSource ("{ado.TglHasil}")
            .Subreport4_usNamaPemeriksaan.SetUnboundFieldSource ("{ado.NamaDetailPeriksa}")
            .Subreport4_usHasilPeriksa.SetUnboundFieldSource ("{ado.Hasil}")
            .Subreport4_usNilaiNormal.SetUnboundFieldSource ("{ado.NilaiNormal}")
            .Subreport4_usGroupBy.SetUnboundFieldSource ("{ado.JenisPeriksa}")
        
            .Section32.Suppress = False
            alphaNumber = alphaNumber + 1
            .Subreport4_txtJudulLab.SetText NumberToAlphabet(alphaNumber) & ". LABORATORIUM"
        End With
    Else
        report6.Section13.Suppress = True
    End If
    
    'B. Radiologi
    Set rs = Nothing
    strSQL = "SELECT KdPelayananRS FROM V_HasilPemeriksaanRadiology WHERE NoPendaftaran='" & mstrNoPen & "'"
''    strSQL = "SELECT KdPelayananRS FROM V_HasilPemeriksaanRadiology WHERE NoCM='" & mstrNoCM & "'"
    Call msubRecFO(rs, strSQL)
    
    If Not rs.EOF Then
        Dim adoRad As New ADODB.Command
        Set adoRad = New ADODB.Command
        adoRad.ActiveConnection = dbConn

''        adoRad.CommandText = "SELECT * FROM V_HasilPemeriksaanRadiology WHERE NoCM='" & mstrNoCM & "' ORDER BY TglHasil"
        adoRad.CommandText = "SELECT * FROM V_HasilPemeriksaanRadiology WHERE NoPendaftaran='" & mstrNoPen & "' ORDER BY TglHasil"
        adoRad.CommandType = adCmdText
        
        report6.Subreport24.OpenSubreport.Database.AddADOCommand dbConn, adoRad
        With report6
            .Subreport24_usNoRad.SetUnboundFieldSource ("{ado.NoRadiology}")
            .Subreport24_udtTglHasil.SetUnboundFieldSource ("{ado.TglHasil}")
            .Subreport24_usNamaPelayanan.SetUnboundFieldSource ("{ado.NamaPemeriksaan}")
            .Subreport24_usDetailPemeriksaan.SetUnboundFieldSource ("{ado.DetailPemeriksaan}")
            .Subreport24_usMemoHasilPeriksa.SetUnboundFieldSource ("{ado.MemoHasilPeriksa}")
''            .Subreport24_usNoPen.SetUnboundFieldSource ("{ado.NoPendaftaran}")
            .Subreport24_usKdPelayananRS.SetUnboundFieldSource ("{ado.KdPelayananRS}")
            
            .Section32.Suppress = False
            alphaNumber = alphaNumber + 1
            .Subreport24_txtHeaderRad.SetText NumberToAlphabet(alphaNumber) & ". RADIOLOGI"
        End With
    Else
        report6.Section23.Suppress = True
    End If
    
''    '5.Pemeriksaan Mata
''    If bolPeriksaMata = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            With report6
''                .Subreport2_txtTanpaKoreksiKiri.SetText IIf(IsNull(rs("TanpaKoreksiKiri")), "-", rs("TanpaKoreksiKiri"))
''                .Subreport2_txtTanpaKoreksiKanan.SetText IIf(IsNull(rs("TanpaKoreksiKanan")), "-", rs("TanpaKoreksiKanan"))
''                .Subreport2_txtDenganKoreksiKiri.SetText IIf(IsNull(rs("DenganKoreksiKiri")), "-", rs("DenganKoreksiKiri"))
''                .Subreport2_txtDenganKoreksiKanan.SetText IIf(IsNull(rs("DenganKoreksiKanan")), "-", rs("DenganKoreksiKanan"))
''                .Subreport2_txtPresbiopiaKiri.SetText IIf(IsNull(rs("PresbiopiaKiri")), "-", rs("PresbiopiaKiri"))
''                .Subreport2_txtPresbiopiaKanan.SetText IIf(IsNull(rs("PresbiopiaKanan")), "-", rs("PresbiopiaKanan"))
''                .Subreport2_txtTekananBolaMataKiri.SetText IIf(IsNull(rs("TekananBolaMataKiri")), "-", rs("TekananBolaMataKiri"))
''                .Subreport2_txtTekananBolaMataKanan.SetText IIf(IsNull(rs("TekananBolaMataKanan")), "-", rs("TekananBolaMataKanan"))
''                .Subreport2_txtMediaKiri.SetText IIf(IsNull(rs("MediaKiri")), "-", rs("MediaKiri"))
''                .Subreport2_txtMediaKanan.SetText IIf(IsNull(rs("MediaKanan")), "-", rs("MediaKanan"))
''                .Subreport2_txtPupilKiri.SetText IIf(IsNull(rs("PupilKiri")), "-", rs("PupilKiri"))
''                .Subreport2_txtPupilKanan.SetText IIf(IsNull(rs("PupilKanan")), "-", rs("PupilKanan"))
''                .Subreport2_txtRetinaKiri.SetText IIf(IsNull(rs("RetinaKiri")), "-", rs("RetinaKiri"))
''                .Subreport2_txtRetinaKanan.SetText IIf(IsNull(rs("RetinaKanan")), "-", rs("RetinaKanan"))
''                .Subreport2_txtMakulaKiri.SetText IIf(IsNull(rs("MaculaKiri")), "-", rs("MaculaKiri"))
''                .Subreport2_txtMakulaKanan.SetText IIf(IsNull(rs("MaculaKanan")), "-", rs("MaculaKanan"))
''                .Subreport2_txtMembedakanWarna.SetText IIf(IsNull(rs("MembedakanWarna")), "-", rs("MembedakanWarna"))
''                .Subreport2_txtKeseimbanganOtot.SetText IIf(IsNull(rs("KeseimbanganOtot")), "-", rs("KeseimbanganOtot"))
''                .Subreport2_txtLainLainMata.SetText IIf(IsNull(rs("Lain-Lain")), "-", rs("Lain-Lain"))
''                numberHeader = numberHeader + 1
''                .Subreport2_txtHeaderMata.SetText numberHeader & ". PEMERIKSAAN MATA"
''            End With
''        Else
''            report6.Section13.Suppress = True
''        End If
''    Else
''        report6.Section13.Suppress = True
''    End If
''
''    '6.Pemeriksaan THT
''    If bolPeriksaTHT = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            With report6
''                .Subreport3_txtCanalisKiri.SetText IIf(IsNull(rs("CanalisKiri")), "-", rs("CanalisKiri"))
''                .Subreport3_txtCanalisKanan.SetText IIf(IsNull(rs("CanalisKanan")), "-", rs("CanalisKanan"))
''                .Subreport3_txtMembranKiri.SetText IIf(IsNull(rs("MembranaKiri")), "-", rs("MembranaKiri"))
''                .Subreport3_txtmembranKanan.SetText IIf(IsNull(rs("MembranaKanan")), "-", rs("MembranaKanan"))
''                .Subreport3_txtReflexKiri.SetText IIf(IsNull(rs("ReflexKiri")), "-", rs("ReflexKiri"))
''                .Subreport3_txtReflexKanan.SetText IIf(IsNull(rs("ReflexKanan")), "-", rs("ReflexKanan"))
''                .Subreport3_txtRetroKiri.SetText IIf(IsNull(rs("RetroKiri")), "-", rs("RetroKiri"))
''                .Subreport3_txtRetroKanan.SetText IIf(IsNull(rs("RetroKanan")), "-", rs("RetroKanan"))
''                .Subreport3_txtMukosaKiri.SetText IIf(IsNull(rs("MukosaKiri")), "-", rs("MukosaKiri"))
''                .Subreport3_txtMukosaKanan.SetText IIf(IsNull(rs("MukosaKanan")), "-", rs("MukosaKanan"))
''                .Subreport3_txtKonkaKiri.SetText IIf(IsNull(rs("ChoncaKiri")), "-", rs("ChoncaKiri"))
''                .Subreport3_txtKonkaKanan.SetText IIf(IsNull(rs("ChoncaKanan")), "-", rs("ChoncaKanan"))
''                .Subreport3_txtSeptumKiri.SetText IIf(IsNull(rs("SeptumKiri")), "-", rs("SeptumKiri"))
''                .Subreport3_txtSeptumKanan.SetText IIf(IsNull(rs("SeptumKanan")), "-", rs("SeptumKanan"))
''                .Subreport3_txtPasaseKiri.SetText IIf(IsNull(rs("PasaseKiri")), "-", rs("PasaseKiri"))
''                .Subreport3_txtPasaseKanan.SetText IIf(IsNull(rs("PasaseKanan")), "-", rs("PasaseKanan"))
''                .Subreport3_txtTonsil.SetText IIf(IsNull(rs("Tonsil")), "-", rs("Tonsil"))
''                .Subreport3_txtPharynx.SetText IIf(IsNull(rs("Pharinx")), "-", rs("Pharinx"))
''                .Subreport3_txtMaksilo.SetText IIf(IsNull(rs("MaksiloFasial")), "-", rs("MaksiloFasial"))
''                .Subreport3_txtParese.SetText IIf(IsNull(rs("Parese")), "-", rs("Parese"))
''                .Subreport3_txtKelenjar.SetText IIf(IsNull(rs("KelenjarGetahBening")), "-", rs("KelenjarGetahBening"))
''                numberHeader = numberHeader + 1
''                .Subreport3_txtHeaderTHT.SetText numberHeader & ". PEMERIKSAAN THT"
''            End With
''        Else
''            report6.Section23.Suppress = True
''        End If
''    Else
''        report6.Section23.Suppress = True
''    End If
''
''    '7.Pemeriksaan Gigi
''    If bolPeriksaGigi = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            With report6
''                '--Gigi Atas
''                .Subreport5_txtPGA1Kanan.SetText IIf(IsNull(rs("PGA1Kanan")), "", rs("PGA1Kanan")): .Subreport5_txtPGA1Kiri.SetText IIf(IsNull(rs("PGA1Kiri")), "", rs("PGA1Kiri"))
''                .Subreport5_txtPGA2Kanan.SetText IIf(IsNull(rs("PGA2Kanan")), "", rs("PGA2Kanan")): .Subreport5_txtPGA2Kiri.SetText IIf(IsNull(rs("PGA2Kiri")), "", rs("PGA2Kiri"))
''                .Subreport5_txtPGA3Kanan.SetText IIf(IsNull(rs("PGA3Kanan")), "", rs("PGA3Kanan")): .Subreport5_txtPGA3Kiri.SetText IIf(IsNull(rs("PGA3Kiri")), "", rs("PGA3Kiri"))
''                .Subreport5_txtPGA4Kanan.SetText IIf(IsNull(rs("PGA4Kanan")), "", rs("PGA4Kanan")): .Subreport5_txtPGA4Kiri.SetText IIf(IsNull(rs("PGA4Kiri")), "", rs("PGA4Kiri"))
''                .Subreport5_txtPGA5Kanan.SetText IIf(IsNull(rs("PGA5Kanan")), "", rs("PGA5Kanan")): .Subreport5_txtPGA5Kiri.SetText IIf(IsNull(rs("PGA5Kiri")), "", rs("PGA5Kiri"))
''                .Subreport5_txtPGA6Kanan.SetText IIf(IsNull(rs("PGA6Kanan")), "", rs("PGA6Kanan")): .Subreport5_txtPGA6Kiri.SetText IIf(IsNull(rs("PGA6Kiri")), "", rs("PGA6Kiri"))
''                .Subreport5_txtPGA7Kanan.SetText IIf(IsNull(rs("PGA7Kanan")), "", rs("PGA7Kanan")): .Subreport5_txtPGA7Kiri.SetText IIf(IsNull(rs("PGA7Kiri")), "", rs("PGA7Kiri"))
''                .Subreport5_txtPGA8Kanan.SetText IIf(IsNull(rs("PGA8Kanan")), "", rs("PGA8Kanan")): .Subreport5_txtPGA8Kiri.SetText IIf(IsNull(rs("PGA8Kiri")), "", rs("PGA8Kiri"))
''                '--Gigi Bawah
''                .Subreport5_txtPGB1Kanan.SetText IIf(IsNull(rs("PGB1Kanan")), "", rs("PGB1Kanan")): .Subreport5_txtPGB1Kiri.SetText IIf(IsNull(rs("PGB1Kiri")), "", rs("PGB1Kiri"))
''                .Subreport5_txtPGB2Kanan.SetText IIf(IsNull(rs("PGB2Kanan")), "", rs("PGB2Kanan")): .Subreport5_txtPGB2Kiri.SetText IIf(IsNull(rs("PGB2Kiri")), "", rs("PGB2Kiri"))
''                .Subreport5_txtPGB3Kanan.SetText IIf(IsNull(rs("PGB3Kanan")), "", rs("PGB3Kanan")): .Subreport5_txtPGB3Kiri.SetText IIf(IsNull(rs("PGB3Kiri")), "", rs("PGB3Kiri"))
''                .Subreport5_txtPGB4Kanan.SetText IIf(IsNull(rs("PGB4Kanan")), "", rs("PGB4Kanan")): .Subreport5_txtPGB4Kiri.SetText IIf(IsNull(rs("PGB4Kiri")), "", rs("PGB4Kiri"))
''                .Subreport5_txtPGB5Kanan.SetText IIf(IsNull(rs("PGB5Kanan")), "", rs("PGB5Kanan")): .Subreport5_txtPGB5Kiri.SetText IIf(IsNull(rs("PGB5Kiri")), "", rs("PGB5Kiri"))
''                .Subreport5_txtPGB6Kanan.SetText IIf(IsNull(rs("PGB6Kanan")), "", rs("PGB6Kanan")): .Subreport5_txtPGB6Kiri.SetText IIf(IsNull(rs("PGB6Kiri")), "", rs("PGB6Kiri"))
''                .Subreport5_txtPGB7Kanan.SetText IIf(IsNull(rs("PGB7Kanan")), "", rs("PGB7Kanan")): .Subreport5_txtPGB7Kiri.SetText IIf(IsNull(rs("PGB7Kiri")), "", rs("PGB7Kiri"))
''                .Subreport5_txtPGB8Kanan.SetText IIf(IsNull(rs("PGB8Kanan")), "", rs("PGB8Kanan")): .Subreport5_txtPGB8Kiri.SetText IIf(IsNull(rs("PGB8Kiri")), "", rs("PGB8Kiri"))
''                '--Pro Ekstraksi Atas
''                .Subreport5_txtPEA1Kanan.SetText IIf(IsNull(rs("PEA1Kanan")), "", rs("PEA1Kanan")): .Subreport5_txtPEA1Kiri.SetText IIf(IsNull(rs("PEA1Kiri")), "", rs("PEA1Kiri"))
''                .Subreport5_txtPEA2Kanan.SetText IIf(IsNull(rs("PEA2Kanan")), "", rs("PEA2Kanan")): .Subreport5_txtPEA2Kiri.SetText IIf(IsNull(rs("PEA2Kiri")), "", rs("PEA2Kiri"))
''                .Subreport5_txtPEA3Kanan.SetText IIf(IsNull(rs("PEA3Kanan")), "", rs("PEA3Kanan")): .Subreport5_txtPEA3Kiri.SetText IIf(IsNull(rs("PEA3Kiri")), "", rs("PEA3Kiri"))
''                .Subreport5_txtPEA4Kanan.SetText IIf(IsNull(rs("PEA4Kanan")), "", rs("PEA4Kanan")): .Subreport5_txtPEA4Kiri.SetText IIf(IsNull(rs("PEA4Kiri")), "", rs("PEA4Kiri"))
''                .Subreport5_txtPEA5Kanan.SetText IIf(IsNull(rs("PEA5Kanan")), "", rs("PEA5Kanan")): .Subreport5_txtPEA5Kiri.SetText IIf(IsNull(rs("PEA5Kiri")), "", rs("PEA5Kiri"))
''                .Subreport5_txtPEA6Kanan.SetText IIf(IsNull(rs("PEA6Kanan")), "", rs("PEA6Kanan")): .Subreport5_txtPEA6Kiri.SetText IIf(IsNull(rs("PEA6Kiri")), "", rs("PEA6Kiri"))
''                .Subreport5_txtPEA7Kanan.SetText IIf(IsNull(rs("PEA7Kanan")), "", rs("PEA7Kanan")): .Subreport5_txtPEA7Kiri.SetText IIf(IsNull(rs("PEA7Kiri")), "", rs("PEA7Kiri"))
''                .Subreport5_txtPEA8Kanan.SetText IIf(IsNull(rs("PEA8Kanan")), "", rs("PEA8Kanan")): .Subreport5_txtPEA8Kiri.SetText IIf(IsNull(rs("PEA8Kiri")), "", rs("PEA8Kiri"))
''                '--Pro Ekstraksi Bawah
''                .Subreport5_txtPEB1Kanan.SetText IIf(IsNull(rs("PEB1Kanan")), "", rs("PEB1Kanan")): .Subreport5_txtPEB1Kiri.SetText IIf(IsNull(rs("PEB1Kiri")), "", rs("PEB1Kiri"))
''                .Subreport5_txtPEB2Kanan.SetText IIf(IsNull(rs("PEB2Kanan")), "", rs("PEB2Kanan")): .Subreport5_txtPEB2Kiri.SetText IIf(IsNull(rs("PEB2Kiri")), "", rs("PEB2Kiri"))
''                .Subreport5_txtPEB3Kanan.SetText IIf(IsNull(rs("PEB3Kanan")), "", rs("PEB3Kanan")): .Subreport5_txtPEB3Kiri.SetText IIf(IsNull(rs("PEB3Kiri")), "", rs("PEB3Kiri"))
''                .Subreport5_txtPEB4Kanan.SetText IIf(IsNull(rs("PEB4Kanan")), "", rs("PEB4Kanan")): .Subreport5_txtPEB4Kiri.SetText IIf(IsNull(rs("PEB4Kiri")), "", rs("PEB4Kiri"))
''                .Subreport5_txtPEB5Kanan.SetText IIf(IsNull(rs("PEB5Kanan")), "", rs("PEB5Kanan")): .Subreport5_txtPEB5Kiri.SetText IIf(IsNull(rs("PEB5Kiri")), "", rs("PEB5Kiri"))
''                .Subreport5_txtPEB6Kanan.SetText IIf(IsNull(rs("PEB6Kanan")), "", rs("PEB6Kanan")): .Subreport5_txtPEB6Kiri.SetText IIf(IsNull(rs("PEB6Kiri")), "", rs("PEB6Kiri"))
''                .Subreport5_txtPEB7Kanan.SetText IIf(IsNull(rs("PEB7Kanan")), "", rs("PEB7Kanan")): .Subreport5_txtPEB7Kiri.SetText IIf(IsNull(rs("PEB7Kiri")), "", rs("PEB7Kiri"))
''                .Subreport5_txtPEB8Kanan.SetText IIf(IsNull(rs("PEB8Kanan")), "", rs("PEB8Kanan")): .Subreport5_txtPEB8Kiri.SetText IIf(IsNull(rs("PEB8Kiri")), "", rs("PEB8Kiri"))
''                '--Pro Konservasi Atas
''                .Subreport5_txtPKA1Kanan.SetText IIf(IsNull(rs("PKA1Kanan")), "", rs("PKA1Kanan")): .Subreport5_txtPKA1Kiri.SetText IIf(IsNull(rs("PKA1Kiri")), "", rs("PKA1Kiri"))
''                .Subreport5_txtPKA2Kanan.SetText IIf(IsNull(rs("PKA2Kanan")), "", rs("PKA2Kanan")): .Subreport5_txtPKA2Kiri.SetText IIf(IsNull(rs("PKA2Kiri")), "", rs("PKA2Kiri"))
''                .Subreport5_txtPKA3Kanan.SetText IIf(IsNull(rs("PKA3Kanan")), "", rs("PKA3Kanan")): .Subreport5_txtPKA3Kiri.SetText IIf(IsNull(rs("PKA3Kiri")), "", rs("PKA3Kiri"))
''                .Subreport5_txtPKA4Kanan.SetText IIf(IsNull(rs("PKA4Kanan")), "", rs("PKA4Kanan")): .Subreport5_txtPKA4Kiri.SetText IIf(IsNull(rs("PKA4Kiri")), "", rs("PKA4Kiri"))
''                .Subreport5_txtPKA5Kanan.SetText IIf(IsNull(rs("PKA5Kanan")), "", rs("PKA5Kanan")): .Subreport5_txtPKA5Kiri.SetText IIf(IsNull(rs("PKA5Kiri")), "", rs("PKA5Kiri"))
''                .Subreport5_txtPKA6Kanan.SetText IIf(IsNull(rs("PKA6Kanan")), "", rs("PKA6Kanan")): .Subreport5_txtPKA6Kiri.SetText IIf(IsNull(rs("PKA6Kiri")), "", rs("PKA6Kiri"))
''                .Subreport5_txtPKA7Kanan.SetText IIf(IsNull(rs("PKA7Kanan")), "", rs("PKA7Kanan")): .Subreport5_txtPKA7Kiri.SetText IIf(IsNull(rs("PKA7Kiri")), "", rs("PKA7Kiri"))
''                .Subreport5_txtPKA8Kanan.SetText IIf(IsNull(rs("PKA8Kanan")), "", rs("PKA8Kanan")): .Subreport5_txtPKA8Kiri.SetText IIf(IsNull(rs("PKA8Kiri")), "", rs("PKA8Kiri"))
''                '--Pro Konservasi Bawah
''                .Subreport5_txtPKB1Kanan.SetText IIf(IsNull(rs("PKB1Kanan")), "", rs("PKB1Kanan")): .Subreport5_txtPKB1Kiri.SetText IIf(IsNull(rs("PKB1Kiri")), "", rs("PKB1Kiri"))
''                .Subreport5_txtPKB2Kanan.SetText IIf(IsNull(rs("PKB2Kanan")), "", rs("PKB2Kanan")): .Subreport5_txtPKB2Kiri.SetText IIf(IsNull(rs("PKB2Kiri")), "", rs("PKB2Kiri"))
''                .Subreport5_txtPKB3Kanan.SetText IIf(IsNull(rs("PKB3Kanan")), "", rs("PKB3Kanan")): .Subreport5_txtPKB3Kiri.SetText IIf(IsNull(rs("PKB3Kiri")), "", rs("PKB3Kiri"))
''                .Subreport5_txtPKB4Kanan.SetText IIf(IsNull(rs("PKB4Kanan")), "", rs("PKB4Kanan")): .Subreport5_txtPKB4Kiri.SetText IIf(IsNull(rs("PKB4Kiri")), "", rs("PKB4Kiri"))
''                .Subreport5_txtPKB5Kanan.SetText IIf(IsNull(rs("PKB5Kanan")), "", rs("PKB5Kanan")): .Subreport5_txtPKB5Kiri.SetText IIf(IsNull(rs("PKB5Kiri")), "", rs("PKB5Kiri"))
''                .Subreport5_txtPKB6Kanan.SetText IIf(IsNull(rs("PKB6Kanan")), "", rs("PKB6Kanan")): .Subreport5_txtPKB6Kiri.SetText IIf(IsNull(rs("PKB6Kiri")), "", rs("PKB6Kiri"))
''                .Subreport5_txtPKB7Kanan.SetText IIf(IsNull(rs("PKB7Kanan")), "", rs("PKB7Kanan")): .Subreport5_txtPKB7Kiri.SetText IIf(IsNull(rs("PKB7Kiri")), "", rs("PKB7Kiri"))
''                .Subreport5_txtPKB8Kanan.SetText IIf(IsNull(rs("PKB8Kanan")), "", rs("PKB8Kanan")): .Subreport5_txtPKB8Kiri.SetText IIf(IsNull(rs("PKB8Kiri")), "", rs("PKB8Kiri"))
''                '--Pro Protesa Atas
''                .Subreport5_txtPDA1Kanan.SetText IIf(IsNull(rs("PDA1Kanan")), "", rs("PDA1Kanan")): .Subreport5_txtPDA1Kiri.SetText IIf(IsNull(rs("PDA1Kiri")), "", rs("PDA1Kiri"))
''                .Subreport5_txtPDA2Kanan.SetText IIf(IsNull(rs("PDA2Kanan")), "", rs("PDA2Kanan")): .Subreport5_txtPDA2Kiri.SetText IIf(IsNull(rs("PDA2Kiri")), "", rs("PDA2Kiri"))
''                .Subreport5_txtPDA3Kanan.SetText IIf(IsNull(rs("PDA3Kanan")), "", rs("PDA3Kanan")): .Subreport5_txtPDA3Kiri.SetText IIf(IsNull(rs("PDA3Kiri")), "", rs("PDA3Kiri"))
''                .Subreport5_txtPDA4Kanan.SetText IIf(IsNull(rs("PDA4Kanan")), "", rs("PDA4Kanan")): .Subreport5_txtPDA4Kiri.SetText IIf(IsNull(rs("PDA4Kiri")), "", rs("PDA4Kiri"))
''                .Subreport5_txtPDA5Kanan.SetText IIf(IsNull(rs("PDA5Kanan")), "", rs("PDA5Kanan")): .Subreport5_txtPDA5Kiri.SetText IIf(IsNull(rs("PDA5Kiri")), "", rs("PDA5Kiri"))
''                .Subreport5_txtPDA6Kanan.SetText IIf(IsNull(rs("PDA6Kanan")), "", rs("PDA6Kanan")): .Subreport5_txtPDA6Kiri.SetText IIf(IsNull(rs("PDA6Kiri")), "", rs("PDA6Kiri"))
''                .Subreport5_txtPDA7Kanan.SetText IIf(IsNull(rs("PDA7Kanan")), "", rs("PDA7Kanan")): .Subreport5_txtPDA7Kiri.SetText IIf(IsNull(rs("PDA7Kiri")), "", rs("PDA7Kiri"))
''                .Subreport5_txtPDA8Kanan.SetText IIf(IsNull(rs("PDA8Kanan")), "", rs("PDA8Kanan")): .Subreport5_txtPDA8Kiri.SetText IIf(IsNull(rs("PDA8Kiri")), "", rs("PDA8Kiri"))
''                '--Pro Protesa Bawah
''                .Subreport5_txtPDB1Kanan.SetText IIf(IsNull(rs("PDB1Kanan")), "", rs("PDB1Kanan")): .Subreport5_txtPDB1Kiri.SetText IIf(IsNull(rs("PDB1Kiri")), "", rs("PDB1Kiri"))
''                .Subreport5_txtPDB2Kanan.SetText IIf(IsNull(rs("PDB2Kanan")), "", rs("PDB2Kanan")): .Subreport5_txtPDB2Kiri.SetText IIf(IsNull(rs("PDB2Kiri")), "", rs("PDB2Kiri"))
''                .Subreport5_txtPDB3Kanan.SetText IIf(IsNull(rs("PDB3Kanan")), "", rs("PDB3Kanan")): .Subreport5_txtPDB3Kiri.SetText IIf(IsNull(rs("PDB3Kiri")), "", rs("PDB3Kiri"))
''                .Subreport5_txtPDB4Kanan.SetText IIf(IsNull(rs("PDB4Kanan")), "", rs("PDB4Kanan")): .Subreport5_txtPDB4Kiri.SetText IIf(IsNull(rs("PDB4Kiri")), "", rs("PDB4Kiri"))
''                .Subreport5_txtPDB5Kanan.SetText IIf(IsNull(rs("PDB5Kanan")), "", rs("PDB5Kanan")): .Subreport5_txtPDB5Kiri.SetText IIf(IsNull(rs("PDB5Kiri")), "", rs("PDB5Kiri"))
''                .Subreport5_txtPDB6Kanan.SetText IIf(IsNull(rs("PDB6Kanan")), "", rs("PDB6Kanan")): .Subreport5_txtPDB6Kiri.SetText IIf(IsNull(rs("PDB6Kiri")), "", rs("PDB6Kiri"))
''                .Subreport5_txtPDB7Kanan.SetText IIf(IsNull(rs("PDB7Kanan")), "", rs("PDB7Kanan")): .Subreport5_txtPDB7Kiri.SetText IIf(IsNull(rs("PDB7Kiri")), "", rs("PDB7Kiri"))
''                .Subreport5_txtPDB8Kanan.SetText IIf(IsNull(rs("PDB8Kanan")), "", rs("PDB8Kanan")): .Subreport5_txtPDB8Kiri.SetText IIf(IsNull(rs("PDB8Kiri")), "", rs("PDB8Kiri"))
''
''                .Subreport5_txtPanorex.SetText IIf(IsNull(rs("Panorex")), "-", rs("Panorex"))
''                .Subreport5_txtProPembersihan.SetText IIf(IsNull(rs("ProDentifrice")), "-", rs("ProDentifrice"))
''                numberHeader = numberHeader + 1
''                .Subreport5_txtHeaderGigi.SetText numberHeader & ". PEMERIKSAAN GIGI"
''            End With
''        Else
''            report6.Section24.Suppress = True
''        End If
''    Else
''        report6.Section24.Suppress = True
''    End If
''
''    '8.Pemeriksaan Lanjut
''    If bolPeriksaKulit = True Or bolPeriksaBedah = True Or bolPeriksaNeurologi = True Then
''        numberHeader = numberHeader + 1
''        report6.Subreport6_txtHeaderLanjut.SetText numberHeader & ". PEMERIKSAAN LANJUT"
''    ElseIf bolPeriksaKulit = False And bolPeriksaBedah = False And bolPeriksaNeurologi = False Then
''        report6.Section14.Suppress = True
''        report6.Section8.Suppress = True
''        report6.Section25.Suppress = True
''    Else
''        report6.Section14.Suppress = True
''        report6.Section8.Suppress = True
''    End If
''
''    'A.Kulit
''    If bolPeriksaKulit = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport6_txtKulitLanjut.SetText IIf(IsNull(rs("KulitDanKelamin")), "-", rs("KulitDanKelamin"))
''            report6.Subreport6_txtJudulKulit.SetText NumberToAlphabet(alphaNumber) & ". KULIT"
''        Else
''            report6.Subreport6_Section1.Suppress = True
''        End If
''    Else
''        report6.Subreport6_Section1.Suppress = True
''    End If
''
''    'B.Bedah
''    If bolPeriksaBedah = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport9_txtBedahLanjut.SetText IIf(IsNull(rs("BedahLanjut")), "-", rs("BedahLanjut"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport9_txtJudulBedah.SetText NumberToAlphabet(alphaNumber) & ". BEDAH"
''        Else
''            report6.Section8.Suppress = True
''        End If
''    Else
''        report6.Section8.Suppress = True
''    End If
''
''    'C.Neurologi
''    If bolPeriksaNeurologi = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport10_txtNeurologi.SetText IIf(IsNull(rs("Neurologi")), "-", rs("Neurologi"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport10_txtJudulNeurologi.SetText NumberToAlphabet(alphaNumber) & ". NEUROLOGI"
''        Else
''            report6.Section14.Suppress = True
''        End If
''    Else
''        report6.Section14.Suppress = True
''    End If
''
''    '2)USG
''    If bolPeriksaUSG = True Then
''        Call msubRecFO(rsC, "SELECT * FROM V_MCU_AmbilPemeriksaanRadiologyUSG WHERE NoPendaftaran='" & mstrNoPen & "'")
''        If Not rsC.EOF Then
''            subNumberHeader = subNumberHeader + 1
''            report6.Subreport11_txtGroup2.SetText subNumberHeader & "). USG"
''            report6.Subreport11_txtHasilRad2.SetText IIf(IsNull(rsC("DetailPemeriksaan")), "-", rsC("DetailPemeriksaan")) & vbNewLine & IIf(IsNull(rsC("MemoHasilPeriksa")), "-", rsC("MemoHasilPeriksa"))
''        Else
''            report6.Section2.Suppress = True
''        End If
''    Else
''        report6.Section2.Suppress = True
''    End If
''
''    '3)Mamografi
''    If bolPeriksaMamografi = True Then
''        Call msubRecFO(rsD, "SELECT * FROM V_MCU_AmbilPemeriksaanRadMamografi WHERE NoPendaftaran='" & mstrNoPen & "'")
''        If Not rsD.EOF Then
''            subNumberHeader = subNumberHeader + 1
''            report6.Subreport12_txtGroup3.SetText subNumberHeader & "). MAMOGRAFI"
''            report6.Subreport12_txtHasilRad3.SetText IIf(IsNull(rsD("DetailPemeriksaan")), "-", rsD("DetailPemeriksaan")) & vbNewLine & IIf(IsNull(rsD("MemoHasilPeriksa")), "-", rsD("MemoHasilPeriksa"))
''        Else
''            report6.Section3.Suppress = True
''        End If
''    Else
''        report6.Section3.Suppress = True
''    End If
''
''    'C.EKG
''    If bolPeriksaEKG = True Then
''        Set rsB = Nothing
''        strSQL = "SELECT * FROM MCU_EKG WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rsB, strSQL)
''        If Not rsB.EOF Then
''            report6.Subreport13_txtEKG.SetText IIf(IsNull(rsB("EKG")), "-", rsB("EKG"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport13_txtJudulEKG.SetText NumberToAlphabet(alphaNumber) & ". EKG"
''        Else
''            report6.Section15.Suppress = True
''        End If
''    Else
''        report6.Section15.Suppress = True
''    End If
''
''    'D.EEG
''    If bolPeriksaEEG = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport14_txtEEG.SetText IIf(IsNull(rs("EEG")), "-", rs("EEG"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport14_txtJudulEEG.SetText NumberToAlphabet(alphaNumber) & ". EEG"
''        Else
''            report6.Section16.Suppress = True
''        End If
''    Else
''        report6.Section16.Suppress = True
''    End If
''
''    'E.Treadmill
''    If bolPeriksaTreadmill = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU_Treadmill WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport15_txtTreadmill.SetText IIf(IsNull(rs("Treadmill")), "-", rs("Treadmill"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport15_txtJudulTreadmill.SetText NumberToAlphabet(alphaNumber) & ". TREADMILL"
''        Else
''            report6.Section17.Suppress = True
''        End If
''    Else
''        report6.Section17.Suppress = True
''    End If
''
''    'F.Densitometri
''    If bolPeriksaDensitometri = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport16_txtDensitometri.SetText IIf(IsNull(rs("Densitometri")), "-", rs("Densitometri"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport16_txtJudulDensitometri.SetText NumberToAlphabet(alphaNumber) & ". DENSITOMETRI"
''        Else
''            report6.Section18.Suppress = True
''        End If
''    Else
''        report6.Section18.Suppress = True
''    End If
''
''    'G.Audiometri
''    If bolPeriksaAudiometri = True Then
''        Set dbrs = Nothing
''        strSQL = "SELECT * FROM V_MCU_AmbilPemeriksaanRadAudiometri WHERE NoPendaftaran='" & mstrNoPen & "'"
''        Call msubRecFO(dbrs, strSQL)
''        If Not dbrs.EOF Then
''            report6.Subreport17_txtAudiometri.SetText IIf(IsNull(dbrs("DetailPemeriksaan")), "-", dbrs("DetailPemeriksaan"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport17_txtJudulAudiometri.SetText NumberToAlphabet(alphaNumber) & ". AUDIOMETRI"
''        Else
''            report6.Section19.Suppress = True
''        End If
''    Else
''        report6.Section19.Suppress = True
''    End If
''
''    'H.Spirometri
''    If bolPeriksaSpiro = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport18_txtSpirometri.SetText IIf(IsNull(rs("SpirometriLanjut")), "-", rs("SPirometriLanjut"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport18_txtJudulSpirometri.SetText NumberToAlphabet(alphaNumber) & ". SPIROMETRI"
''        Else
''            report6.Section20.Suppress = True
''        End If
''    Else
''        report6.Section20.Suppress = True
''    End If
''
''    'I.Visus
''    If bolPeriksaVisus = True Then
''        Set rs = Nothing
''        strSQL = "SELECT * FROM MCU_PemeriksaanVisus WHERE NoRegistrasi='" & mstrNoPen & "'"
''        Call msubRecFO(rs, strSQL)
''
''        If Not rs.EOF Then
''            report6.Subreport19_txtVOD.SetText IIf(IsNull(rs("VOD")), "-", rs("VOD"))
''            report6.Subreport19_txtVOS.SetText IIf(IsNull(rs("VOS")), "-", rs("VOS"))
''            report6.Subreport19_txtTesButaWarna.SetText IIf(IsNull(rs("TesButaWarna")), "-", rs("TesButaWarna"))
''            alphaNumber = alphaNumber + 1
''            report6.Subreport19_txtJudulVisus.SetText NumberToAlphabet(alphaNumber) & ". VISUS"
''        Else
''            report6.Section21.Suppress = True
''        End If
''    Else
''        report6.Section21.Suppress = True
''    End If
''
''    '10.Kesimpulan
''    '11.Saran
''    Set rs = Nothing
''    strSQL = "SELECT * FROM V_HasilPeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''    Call msubRecFO(rs, strSQL)
''
''    If Not rs.EOF Then
''        With report6
''            .Subreport8_txtKesimpulan.SetText IIf(IsNull(rs("Kesimpulan")), "-", rs("Kesimpulan"))
''            .Subreport8_txtSaran.SetText IIf(IsNull(rs("Saran")), "-", rs("Saran"))
''             numberHeader = numberHeader + 1
''            .Subreport8_txtHeaderKesimpulan.SetText numberHeader & ". KESIMPULAN"
''            numberHeader = numberHeader + 1
''            .Subreport8_txtHeaderSaran.SetText numberHeader & ". SARAN"
''        End With
''    End If
''
''    '12.Tim Dokter
''    'L.Tim Dokter
''    Set rs = Nothing
''    strSQL = "SELECT * FROM V_TimDokterPemeriksaMCU WHERE NoRegistrasi='" & mstrNoPen & "'"
''    Call msubRecFO(rs, strSQL)
''
''    If Not rs.EOF Then
''        With report6
''            .Subreport20_txtUmum.SetText IIf(IsNull(rs("DokterUmum")), "-", rs("DokterUmum"))
''
''            If bolPeriksaRad = True Or bolPeriksaUSG = True Or bolPeriksaMamografi = True Then
''                .Subreport20_txtRadTim.SetText IIf(IsNull(rs("DokterRad")), "-", rs("DokterRad"))
''            Else
''                .Subreport20_Section5.Suppress = True
''            End If
''
''            If bolPeriksaLab = True Then
''                .Subreport20_txtLabTim.SetText IIf(IsNull(rs("DokterLab")), "-", rs("DokterLab"))
''            Else
''                .Subreport20_Section6.Suppress = True
''            End If
''
''            If bolPeriksaJantung = True Or bolPeriksaEKG = True Then
''                .Subreport20_txtJantungTim.SetText IIf(IsNull(rs("DokterJantung")), "-", rs("DokterJantung"))
''            Else
''                .Subreport20_Section7.Suppress = True
''            End If
''
''            If bolPeriksaDalam = True Or bolPeriksaEKG = True Or bolPeriksaTreadmill = True Then
''                .Subreport20_txtPenyakitDalamTim.SetText IIf(IsNull(rs("DokterDalam")), "-", rs("DokterDalam"))
''            Else
''                .Subreport20_Section18.Suppress = True
''            End If
''
''            If bolPeriksaMata = True Then
''                .Subreport20_txtMataTim.SetText IIf(IsNull(rs("DokterMata")), "-", rs("DokterMata"))
''            Else
''                .Subreport20_Section11.Suppress = True
''            End If
''
''            If bolPeriksaTHT = True Then
''                .Subreport20_txtTHTTim.SetText IIf(IsNull(rs("DokterTHT")), "-", rs("DokterTHT"))
''            Else
''                .Subreport20_Section13.Suppress = True
''            End If
''
''            If bolPeriksaGigi = True Then
''                .Subreport20_txtGigiTim.SetText IIf(IsNull(rs("DokterGigi")), "-", rs("DokterGigi"))
''            Else
''                .Subreport20_Section12.Suppress = True
''            End If
''
''            If bolPeriksaSaraf = True Then
''                .Subreport20_txtSarafTim.SetText IIf(IsNull(rs("DokterSaraf")), "-", rs("DokterSaraf"))
''            Else
''                .Subreport20_Section15.Suppress = True
''            End If
''
''            If bolPeriksaParu = True Then
''                .Subreport20_txtParuTim.SetText IIf(IsNull(rs("DokterParu")), "-", rs("DokterParu"))
''            Else
''                .Subreport20_Section16.Suppress = True
''            End If
''
''            If bolPeriksaKulit = True Then
''                .Subreport20_txtKulitTim.SetText IIf(IsNull(rs("DokterKulit")), "-", rs("DokterKulit"))
''            Else
''                .Subreport20_Section14.Suppress = True
''            End If
''
''            If bolPeriksaBedah = True Then
''                .Subreport20_txtBedahTim.SetText IIf(IsNull(rs("DokterBedah")), "-", rs("DokterBedah"))
''            Else
''                .Subreport20_Section17.Suppress = True
''            End If
''
''            .Subreport20_txtDokterPemeriksa.SetText IIf(IsNull(rs("DokterUmum")), "-", rs("DokterUmum"))
''            .Subreport20_txtTglCetak.SetText "Bandung, " & Format(Now, "dd mmmm yyyy")
''
''            numberHeader = numberHeader + 1
''            .Subreport20_txtHeaderTimDokter.SetText numberHeader & ". TIM DOKTER"
''        End With
''    End If
    
Exit Sub
pesan:
    Set frmCetakResumeMedisNew = Nothing
    Screen.MousePointer = vbDefault
End Sub

Public Function NumberToAlphabet(Number As Integer)
On Error GoTo pesan

    Select Case Number
        Case 1
            NumberToAlphabet = "A"
        Case 2
            NumberToAlphabet = "B"
        Case 3
            NumberToAlphabet = "C"
        Case 4
            NumberToAlphabet = "D"
        Case 5
            NumberToAlphabet = "E"
        Case 6
            NumberToAlphabet = "F"
        Case 7
            NumberToAlphabet = "G"
        Case 8
            NumberToAlphabet = "H"
        Case 9
            NumberToAlphabet = "I"
        Case 10
            NumberToAlphabet = "J"
        Case 11
            NumberToAlphabet = "K"
        Case 12
            NumberToAlphabet = "L"
        Case 13
            NumberToAlphabet = "M"
        Case 14
            NumberToAlphabet = "N"
        Case 15
            NumberToAlphabet = "O"
        Case 16
            NumberToAlphabet = "P"
        Case 17
            NumberToAlphabet = "Q"
        Case 18
            NumberToAlphabet = "R"
        Case 19
            NumberToAlphabet = "S"
        Case 20
            NumberToAlphabet = "T"
        Case 21
            NumberToAlphabet = "U"
        Case 22
            NumberToAlphabet = "V"
        Case 23
            NumberToAlphabet = "W"
        Case 24
            NumberToAlphabet = "X"
        Case 25
            NumberToAlphabet = "Y"
        Case 26
            NumberToAlphabet = "Z"
    End Select
    
Exit Function
pesan:
    Call msubPesanError
End Function

Private Sub Form_Resize()
CRViewer1.Top = 0
CRViewer1.Left = 0
CRViewer1.Height = ScaleHeight
CRViewer1.Width = ScaleWidth

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetakResumeMedisNew = Nothing
    Screen.MousePointer = vbDefault
End Sub
