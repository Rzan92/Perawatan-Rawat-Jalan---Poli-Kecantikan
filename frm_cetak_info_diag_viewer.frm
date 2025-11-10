VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frm_cetak_info_diag_viewer 
   Caption         =   "Cetak Info Diagnosa"
   ClientHeight    =   7020
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5820
   Icon            =   "frm_cetak_info_diag_viewer.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   5820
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
Attribute VB_Name = "frm_cetak_info_diag_viewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Report As New cr_info_diagnosa

Private Sub Form_Load()
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2

    Dim adocomd As New ADODB.Command
    Call openConnection

    adocomd.ActiveConnection = dbConn
    If mblnStatusCetakRD = True Then
        adocomd.CommandText = "select distinct * from V_DaftarDiagnosaPasienx where nocm = '" & frmTransaksiPasien.txtNoCM.Text & "'"
    Else
        adocomd.CommandText = "select distinct * from V_DaftarDiagnosaPasienx where nocm = '" & frmTransaksiPasien.txtNoCM.Text & "'"
    End If
    adocomd.CommandType = adCmdText

    Report.Database.AddADOCommand dbConn, adocomd

    With Report
        .usNoCM.SetUnboundFieldSource ("{ado.nocm}")
        .usNama.SetUnboundFieldSource ("{Ado.nama pasien}")
        .usjeniskelamin.SetUnboundFieldSource ("{Ado.jk}")
        .udTgl.SetUnboundFieldSource ("{Ado.TglPeriksa}")
        .uskodeICD.SetUnboundFieldSource ("{Ado.Kddiagnosa}")
        .usdiagICD.SetUnboundFieldSource ("{Ado.diagnosa}")
        .usjenisdiagnosa.SetUnboundFieldSource ("{Ado.jenisdiagnosa}")
        .UsDokter.SetUnboundFieldSource ("{ado.dokter pemeriksa}")
        .usruang.SetUnboundFieldSource ("{ado.ruang periksa}")
        .usUmur.SetUnboundFieldSource ("{Ado.umur}")
        .Text1.SetText strNNamaRS & " " & strkelasRS & " " & strketkelasRS
        .Text3.SetText strNAlamatRS
        .Text300.SetText "INSTALASI RAWAT JALAN"
        .Text400.SetText "TELP. " & strNTeleponRS & "  " & strNKotaRS & "  " & "Kode Pos " & " " & strNKodepos & " "
    End With

    Screen.MousePointer = vbHourglass
    If vLaporan = "view" Then
        With CRViewer1
            .ReportSource = Report
            .ViewReport
            .Zoom 1
        End With
    Else
        Report.PrintOut False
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
    Set frm_cetak_info_diag_viewer = Nothing
End Sub
