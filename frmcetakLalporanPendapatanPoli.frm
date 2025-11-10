VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakLaporanPendapatanPoli 
   Caption         =   "Cetak Laporan Pendapatan Poli"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   Icon            =   "frmcetakLalporanPendapatanPoli.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3030
   ScaleWidth      =   4560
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
      EnableRefreshButton=   -1  'True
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
Attribute VB_Name = "frmCetakLaporanPendapatanPoli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New crCetakLaporanPendapatanPoli

Private Sub Form_Load()
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2

    Dim adocomd As New ADODB.Command

    Me.WindowState = 2
    Screen.MousePointer = vbHourglass
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn

    Me.Caption = "Medifirst2000 - Cetak Laporan Pendapatan Poli"
    Set Report = New crCetakLaporanPendapatanPoli

    dbcmd.CommandText = strSQL
    dbcmd.CommandType = adCmdText
    With Report
        .Database.AddADOCommand dbConn, dbcmd
'
        .Text4.SetText strNNamaRS
        .Text5.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & " Telp. " & strNTeleponRS
        .Text6.SetText strWebsite & ", " & strEmail
        .Text7.SetText "LAPORAN PENDAPATAN " & UCase(mstrNamaRuangan)
        .txtPeriode.SetText Format(mdTglAwal, "yyyy/MM/dd HH:mm:ss") & " s/d " & Format(mdTglAkhir, "yyyy/MM/dd HH:mm:ss")

        .JenisPasien.SetUnboundFieldSource ("{ado.JenisPasien}")
        .Deskripsi.SetUnboundFieldSource ("{ado.Deskripsi}")
        .TotalBiaya.SetUnboundFieldSource ("{ado.TotalBiaya}")
        .TotalHarusDibayar.SetUnboundFieldSource ("{ado.TotalBayar}")
        .totalHUtangPenjamin.SetUnboundFieldSource ("{ado.HP}")
        .Pembebasan.SetUnboundFieldSource ("{ado.Pembebasan}")
        .TanggunganRS.SetUnboundFieldSource ("{ado.JmlTanggunganRs}")
        .ucAdm.SetUnboundFieldSource ("{ado.BiayaAdministrasi}")
        

    End With
'    Screen.MousePointer = vbHourglass
'    If vLaporan = "view" Then
        With CRViewer1
            .ReportSource = Report
            .ViewReport
            .Zoom (100)
        End With
'    Else
'        Report.PrintOut False
'        Unload Me
'    End If

    Screen.MousePointer = vbDefault
    Exit Sub
errLoad:
    Screen.MousePointer = vbDefault
    Call msubPesanError
End Sub

Private Sub Form_Resize()
    CRViewer1.Top = 0
    CRViewer1.Left = 0
    CRViewer1.Height = ScaleHeight
    CRViewer1.Width = ScaleWidth
End Sub

Private Sub Form_Unload(Cancel As Integer)

    Set frmCetakLaporanPendapatanPoli = Nothing
End Sub

