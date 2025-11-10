VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakSuratKeterangan 
   Caption         =   "Cetak Surat Keterangan"
   ClientHeight    =   7065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5865
   Icon            =   "frmCetakSuratKeterangan.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   7065
   ScaleWidth      =   5865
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
Attribute VB_Name = "frmCetakSuratKeterangan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rptSuratKeterangan As New crSuratKeterangan
Dim rptSuratKeteranganNarkoba As New crSuratKeteranganNarkoba
Public noidentitas As String

Private Sub Form_Load()
    Dim adocomd As New ADODB.Command
    Dim bln As String
    On Error GoTo errLoad

    If pilihcetak = "Narkoba" Then
        bln = Format(Now, "MM")
        Select Case bln
            Case "01"
                bln = "I"
            Case "02"
                bln = "II"
            Case "03"
                bln = "III"
            Case "04"
                bln = "IV"
            Case "05"
                bln = "V"
            Case "06"
                bln = "VI"
            Case "07"
                bln = "VII"
            Case "08"
                bln = "VIII"
            Case "09"
                bln = "IX"
            Case "10"
                bln = "X"
            Case "11"
                bln = "XI"
            Case "12"
                bln = "XII"
        End Select
    
        Screen.MousePointer = vbHourglass
        Me.WindowState = 2
    
   
    
        With rptSuratKeteranganNarkoba
            .Text1.SetText "PEMERINTAH " & UCase(strNKotaRS)
''            .Text1.SetText "DINAS KESEHATAN PROPINSI DKI JAKARTA " '& UCase(strNKotaRS)
            .txtNamaRumahSakit.SetText strNNamaRS
            .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
            '.txtAlamat2.SetText strNKota
            .Text2.SetText UCase(strNKotaRS)
'            .Text6.SetText LCase(strNKotaRS) & ", dengan ini menerangkan dengan sebenarnya bahwa: "
            .txtTanggal2.SetText strNKotaRS & ", " & Format(Date, "dd mmmm yyyy")
            .Text5.SetText "Kode Pos : " & strNKodepos
            
             If frmSuratKeterangan.dcDokterPenguji.Text = "Dr. Kartikaningrum, SpKJ" Then
            
                .txtNomorPegawai.SetText "NIP."
                
            Else
                .txtNomorPegawai.SetText "SIP."
                
            End If
            
'            .Text25.SetText Format(frmSuratKeterangan.dtpAwal, "dd MMMM yyyy")
'            .Text25.SetText strNKotaRS & ", " & Format(Date, "dd mmmm yyyy")
'            .Text25.SetText Format(frmSuratKeterangan.dtpAwal, "dd MMMM yyyy")
            .txtNomorSurat.SetText (frmSuratKeterangan.suratKe) & "/PZ"
            .txtBulan.SetText bln
            .txtTahun.SetText Format(Now, "yy")
            .txtNIP.SetText (frmSuratKeterangan.txtNIP.Text)
            .txtNama.SetText (frmSuratKeterangan.txtNama.Text)
            '.txtJenisKelamin.SetText (frmSuratKeterangan.txtJenisKelamin.Text) '(frmSuratKeterangan.txtTempat.Text)
            .txtTTL.SetText (frmSuratKeterangan.txtTempat.Text) & ", " & Format((frmSuratKeterangan.txtTglLahir.Text), "dd MMMM yyyy")
            
            .txtNomorIdentitasDiri.SetText (frmSuratKeterangan.txtNoIdentitas)
                       
            
            '.txtNomorIdentitasDiri.SetText (frmDaftarPasienRJ.noidentitas)
           
            
            
            '.txtPekerjaan.SetText (frmSuratKeterangan.dcPekerjaan.Text)
            .txtAdress.SetText (frmSuratKeterangan.txtKeterangan.Text)
            .txtNamaDokter2.SetText (frmSuratKeterangan.dcDokterPenguji.Text)
'            .txtTinggi.SetText (frmSuratKeterangan.txtTinggi.Text) & " Cm "
'            .txtBerat.SetText (frmSuratKeterangan.txtBerat.Text) & " Kg "
'            .txtGolDarah.SetText (frmSuratKeterangan.dcGolDarah.Text)
'            .txtTekDarah.SetText (frmSuratKeterangan.txtTekanan.Text)
'            .txtTekDarah2.SetText (frmSuratKeterangan.txtTekanan2.Text)
'            .txtKeperluan.SetText (frmSuratKeterangan.txtKeperluan.Text)
            .txtNoCM.SetText "/RM " & frmDaftarPasienRJ.dgDaftarPasienRJ.Columns("NoCM").Value
            If frmSuratKeterangan.chkKopSiah.Value = Unchecked Then
                .Picture1.Suppress = True
                .Text1.Suppress = True
                .txtNamaRumahSakit.Suppress = True
                .txtAlamat.Suppress = True
                .Text2.Suppress = True
                .Text5.Suppress = True
'                .Line3.Suppress = True
                .Line2.Suppress = True
            Else
                .Picture1.Suppress = True 'NOt True
                .Text1.Suppress = Not True
                .txtNamaRumahSakit.Suppress = Not True
                .txtAlamat.Suppress = Not True
                .Text2.Suppress = Not True
                .Text5.Suppress = Not True
'                .Line3.Suppress = Not True
                .Line2.Suppress = Not True
            End If
        End With
        'chkKopSiah
        
            
        CRViewer1.ReportSource = rptSuratKeteranganNarkoba
        CRViewer1.Zoom 1
        CRViewer1.ViewReport
        Screen.MousePointer = vbDefault
        
    Else
    bln = Format(Now, "MM")
        Select Case bln
            Case "01"
                bln = "I"
            Case "02"
                bln = "II"
            Case "03"
                bln = "III"
            Case "04"
                bln = "IV"
            Case "05"
                bln = "V"
            Case "06"
                bln = "VI"
            Case "07"
                bln = "VII"
            Case "08"
                bln = "VIII"
            Case "09"
                bln = "IX"
            Case "10"
                bln = "X"
            Case "11"
                bln = "XI"
            Case "12"
                bln = "XII"
        End Select
    
        Screen.MousePointer = vbHourglass
        Me.WindowState = 2
    
        With rptSuratKeterangan
        
            .Text1.SetText "PEMERINTAH " & UCase(strNKotaRS)
''            .Text1.SetText "PEMERINTAH PROVINSI DAERAH KHUSUS IBU KOTA JAKARTA"
            '.txtNamaRS.SetText "RSUD KELAS " & UCase(strkelasRS) & " " & UCase(strketkelasRS)
            .txtNamaRS.SetText strNNamaRS
            
'            .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & ". " & " Telp : " & strNTeleponRS & ", Fax : " & strNTeleponRS
            .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & " Telp : " & strNTeleponRS & ""
            
'            .txtKodePos.SetText "Kode Pos : " & strNKodepos
            '.txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " Telp : " & strNTeleponRS & ", Fax : " & strNTeleponRS
'            .txtAlamat.SetText strNAlamatRS & ", " & Jakarta Timur. & " Telp : " & (021) 8628686 & ", Fax : (021) 8628659"
            '.txtAlamat2.SetText strWebsite & ", " & strEmail
            '.text2.SetText UCase(strNKotaRS)
''            .Text2.SetText "JAKARTA"
            
            If frmSuratKeterangan.dcDokterPenguji.Text = "Dr. Kartikaningrum, SpKJ" Then
            
                .txtNomorPegawai.SetText "NIP."
                
            Else
                .txtNomorPegawai.SetText "SIP."
                
            End If
            
            
            .Text6.SetText StrConv(strNKotaRS, vbProperCase) & ", dengan ini menerangkan dengan sebenarnya bahwa: "
            .txtTanggal2.SetText strNKotaRS & ", " & Format(Date, "dd mmmm yyyy")
    
            .txtTanggal2.SetText Format(frmSuratKeterangan.dtpAwal, "dd MMMM yyyy")
    
            .txtBulan.SetText bln
            .txtTahun.SetText Format(Now, "yyyy")
            .txtNIP.SetText (frmSuratKeterangan.txtNIP.Text)
            .txtNama.SetText (frmSuratKeterangan.txtNama.Text)
            .txtJenisKelamin.SetText (frmSuratKeterangan.txtJenisKelamin.Text) '(frmSuratKeterangan.txtTempat.Text)
            .txtTTL.SetText (frmSuratKeterangan.txtTempat.Text) & ", " & (frmSuratKeterangan.txtTglLahir.Text)
            .txtPekerjaan.SetText (frmSuratKeterangan.dcPekerjaan.Text)
            '.txtNomorIdentitasDiri.SetText (frmDaftarPasienRJ.noIdentitas)
            .txtAdress.SetText (frmSuratKeterangan.txtKeterangan.Text)
            .txtNamaDokter2.SetText (frmSuratKeterangan.dcDokterPenguji.Text)
            .txtTinggi.SetText (frmSuratKeterangan.txtTinggi.Text) & " Cm "
            .txtBerat.SetText (frmSuratKeterangan.txtBerat.Text) & " Kg "
            .txtGolDarah.SetText (frmSuratKeterangan.dcGolDarah.Text)
            .txtTekDarah.SetText (frmSuratKeterangan.txtTekanan.Text)
            .txtTekDarah2.SetText (frmSuratKeterangan.txtTekanan2.Text)
            .txtKeperluan.SetText (frmSuratKeterangan.txtKeperluan.Text)
            .txtNoCM.SetText frmDaftarPasienRJ.dgDaftarPasienRJ.Columns("NoCM").Value
        End With
    
        CRViewer1.ReportSource = rptSuratKeterangan
        CRViewer1.Zoom 1
        CRViewer1.ViewReport
        Screen.MousePointer = vbDefault
    End If
    Exit Sub

errLoad:
    Call msubPesanError
End Sub

Private Sub Form_Resize()
    CRViewer1.Top = 0
    CRViewer1.Left = 0
    CRViewer1.Height = ScaleHeight
    CRViewer1.Width = ScaleWidth
End Sub

