VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frm_cetak_RincianBiaya_2 
   Caption         =   "Laporan Cetak Rincian Biaya Sementara"
   ClientHeight    =   6480
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4875
   Icon            =   "frm_cetak_RincianBiaya2_.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6480
   ScaleWidth      =   4875
   Begin VB.CommandButton cmdCetak 
      Caption         =   "&Option"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   880
      TabIndex        =   1
      Top             =   440
      Width           =   975
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4695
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
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "frm_cetak_RincianBiaya_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim report2 As New cr_RincianBiayaResep_2
Dim Aon As Boolean
Dim CurTotalPisan As Currency
Dim CurTotalDiskon As Currency

Private Sub cmdCetak_Click()
    report2.PrinterSetup Me.hWnd
    CRViewer1.Refresh
End Sub

Private Sub CetakDetail()
    On Error GoTo Errload
    Dim adocomd As New ADODB.Command

    Screen.MousePointer = vbHourglass
    Me.WindowState = 2

    strSQL = "select * " & _
           " from V_JudulRincianBiayaSementara where " & _
           " nopendaftaran ='" & mstrNoPen & "'"
    Call msubRecFO(rs, strSQL)

    
    With report2
        .Text1.SetText strNNamaRS
        .txtNoPendaftaran.SetText rs("nopendaftaran")
        .txtNoCM.SetText rs("nocm")
        .txtnmpasien.SetText rs("nama pasien") & " / " & IIf(rs("JK").Value = "P", "Wanita", "Pria")
        .txtklpkpasien.SetText rs("jenispasien")
        .txtPenjamin.SetText IIf(IsNull(rs("NamaPenjamin")), "Sendiri", rs("NamaPenjamin"))
        .txtruangan.SetText mstrNamaRuangan
        .txtUmur.SetText rs("Umur") & " / " & rs("TglLahir")
        
        Call msubRecFO(rs, "SELECT TOP 1 IdAsuransi FROM dbo.AsuransiPasien WHERE NoCM='" & .txtNoCM.Text & "' ORDER BY QAsuransiPasien DESC")
        If rs.EOF = False Then
            .txtNoKartu.SetText IIf(.txtPenjamin.Text = "Sendiri", "-", IIf(IsNull(rs("IdAsuransi")) = True, "-", rs("IdAsuransi")))
        Else
            .txtNoKartu.SetText "-"
        End If
        
        strSQLx = "SELECT DokterPemeriksa,operator,NamaRuangan FROM V_BiayaPemakaianObatAlkes WHERE NoPendaftaran='" & mstrNoPen & "' and noresep='" & strnoresep & "' ORDER BY noresep desc"
        Set rsC = Nothing
        rsC.Open strSQLx, dbConn, adOpenForwardOnly, adLockReadOnly
        
'        CurTotalDiskon = 0
        CurTotalDiskon = strDiskon
        CurTotalPisan = 0
'        'strSQL = "select SUM(totaldiskon),sum(BiayaTotal)- SUM(totaldiskon) from v_StrukDetailPemakaianAlkes WHERE (NoPendaftaran = '" & mstrNoPen & "') and noResep='" & strnoresep & "'"
'        strSQL = "select SUM(totaldiskon),sum(BiayaTotal)- SUM(totaldiskon) from v_StrukDetailPemakaianAlkes_2 WHERE (NoPendaftaran = '" & mstrNoPen & "') and noResep='" & strnoresep & "'"
'        Call msubRecFO(rsAplikasi, strSQL)
'        If rs.RecordCount = 0 Then
'            strDiskon = 0
'        Else
'            CurTotalDiskon = IIf(IsNull(rsAplikasi(0)), 0, rsAplikasi(0))
'            CurTotalPisan = IIf(IsNull(rsAplikasi(1)), 0, rsAplikasi(1))
'        End If

        
        If rsC.EOF = False Then
            .txtNamaDokter.SetText IIf(IsNull(rsC("DokterPemeriksa")), "-", rsC("DokterPemeriksa"))
            .Text7.SetText IIf(IsNull(rsC("Operator")), "-", rsC("Operator"))
            .txtNamaRuangan.SetText IIf(IsNull(rsC("NamaRuangan")), "-", rsC("NamaRuangan"))
        End If

        Set dbcmd = New ADODB.Command
            'dbcmd.CommandText = "SELECT * FROM v_StrukDetailPemakaianAlkes " _
                              & "WHERE (NoPendaftaran = '" & mstrNoPen & "') and noResep='" & strnoresep & "' ORDER BY TglPelayanan, Nama_Item"
'            dbcmd.CommandText = "SELECT * FROM v_StrukDetailPemakaianAlkes_2 " _
'                              & "WHERE (NoPendaftaran = '" & mstrNoPen & "') and noResep='" & strnoresep & "' ORDER BY TglPelayanan, Nama_Item"
    
            dbcmd.CommandText = "SELECT * FROM V_RincianTotalBiayaPelayananObatAlkesApotik " _
                              & "WHERE (NoPendaftaran = '" & mstrNoPen & "' and NoResep ='" & strnoresep & "') ORDER BY TglPelayanan, Nama_Item"
        
        dbcmd.CommandType = adCmdText
        report2.Database.AddADOCommand dbConn, dbcmd
        
        .usSatuan.SetUnboundFieldSource ("{ado.SatuanJmlK}")
        .udtanggal.SetUnboundFieldSource ("{Ado.tglpelayanan}")
        .usNoResep.SetUnboundFieldSource ("{Ado.NoResep}")
        .ucbiayasatuan.SetUnboundFieldSource ("{Ado.harga_item}")
        '.usSatuan.SetUnboundFieldSource (Format("{Ado.harga_item2}", "##.###"))
        .ucHrgSatuan.SetUnboundFieldSource ("{Ado.harga_item}")
        .ustindakan.SetUnboundFieldSource ("{Ado.nama_item}")
        .unQtyTotal.SetUnboundFieldSource ("{Ado.jml_item}")
        .ucGrandTotal.SetUnboundFieldSource ("{Ado.BiayaTotal}")
'        .ucGrandTotal.SetUnboundFieldSource ("{Ado.TotalBiaya}")
'        .UnboundNumber4.SetUnboundFieldSource ("{Ado.biayaTotal}")
        .txtDiskon.SetText Format(CurTotalDiskon, "###,###,##0")
'        .txtGrandTotal.SetText Format(CurTotalPisan, "###,###,##0")
        .unRacikanKe.SetUnboundFieldSource ("{ado.No_Item}")
        .usJenisObat.SetUnboundFieldSource ("{ado.JenisObat}")
'        .txtTotalHarusDibayar.SetText strHarusDiBayar
        
'        strSQL2 = "SELECT SUM(TotalHutangPenjamin) as TotJmlTanggungan, SUM(TotalTanggunganRS) as TotTanggunganRS, SUM(TotalHarusDibayar) as TotHrsDibyrPsn, SUM(BiayaTotal) as TotBiayaTotal " & _
'        " FROM v_strukrincianresepsementara  WHERE (NoPendaftaran = '" & mstrNoPen & "' and NoResep ='" & strnoresep & "')"
        
        strSQL2 = "SELECT SUM(TotalHutangPenjamin) as TotJmlTanggungan, SUM(TotalTanggunganRS) as TotTanggunganRS, SUM(TotalHarusDibayar) as TotHrsDibyrPsn, SUM(BiayaTotal) as TotBiayaTotal, SUM(TotalPembebasan) AS TotPembebasan " & _
        " FROM v_strukrincianresepsementara  WHERE (NoPendaftaran = '" & mstrNoPen & "' and NoResep ='" & strnoresep & "')"

        Set rsD = Nothing
        rsD.Open strSQL2, dbConn, adOpenForwardOnly, adLockReadOnly

        If rsD.EOF = True Then
            .txtGrandTotal.SetText 0
        Else
'            .txtGrandTotal.SetText Format(IIf(rsD("TotBiayaTotal").value = 0, 0, FormatPembulatan(CDbl(rsD("TotBiayaTotal").value), mstrKdInstalasiLogin)), "###,###,##0")
            .txtGrandTotal.SetText Format(IIf(rsD("TotHrsDibyrPsn").Value = 0, 0, FormatPembulatan(CDbl(rsD("TotHrsDibyrPsn").Value), mstrKdInstalasiLogin)), "###,###,##0")
            .txtDiskon.SetText Format(IIf(rsD("TotPembebasan").Value = 0, 0, FormatPembulatan(CDbl(rsD("TotPembebasan").Value), mstrKdInstalasiLogin)), "###,###,##0")
        End If
        
    End With
        If vLaporan = "Print" Then
            report2.PrintOut False
            Unload Me
        Else
            With CRViewer1
                .ReportSource = report2
                .ViewReport
                .Zoom 100
            End With
        End If


    Screen.MousePointer = vbDefault
    Exit Sub
Errload:
    Call msubPesanError
    'Resume 0
End Sub


Private Sub Form_Load()
'If BisaCetakStruk723 = True Then
'    If MsgBox("Cetak struk 7/23 ?", vbYesNo, "Struk 7/23") = vbNo Then
'        Call CetakDetail
'    Else
'        Call Cetak723
'        Call Cetak723
'    End If
'Else
    Call CetakDetail
'End If
End Sub

Private Sub Form_Resize()
    If vLaporan = "Print" Then
    Else
        CRViewer1.Top = 0
        CRViewer1.Left = 0
        CRViewer1.Height = ScaleHeight
        CRViewer1.Width = ScaleWidth
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Call frmDaftarPasienRJ.PostingHutangPenjaminPasien_AU("U")
    Set frm_cetak_RincianBiaya_2 = Nothing
    'strnoresep = ""
    'mstrNoPen = ""


End Sub
