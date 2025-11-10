VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmcetakSuratRujukan 
   Caption         =   "crhasillab"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4635
   Icon            =   "frmCetakSuratRujukan.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4635
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7005
      Left            =   -15
      TabIndex        =   0
      Top             =   0
      Width           =   5805
      DisplayGroupTree=   0   'False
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
      EnableAnimationControl=   0   'False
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
Attribute VB_Name = "frmcetakSuratRujukan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Report As New crCetakSuratRujukan

Private Sub Form_Load()
    Dim intBanyaknyaBaris As Integer
   
'  Report = New crCetakSuratRujukan
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2

    Dim adocomd As New ADODB.Command
    Call openConnection

 

    adocomd.ActiveConnection = dbConn
    adocomd.CommandText = strSQL
    adocomd.CommandType = adCmdText
'    Report = Null
    Report.Database.AddADOCommand dbConn, adocomd
    With Report
        

        .Text1.SetText strNNamaRS
        .Text2.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & " Telp. " & strNTeleponRS
        .Text3.SetText strWebsite & ", " & strEmail
        .SelectPrinter sDriver, sPrinter, vbNull
        .txtKota.SetText strNKotaRS
        
        
        settingreport Report, sPrinter, sDriver, sUkuranKertas, sDuplex, sOrientasKertas
        .usNama.SetUnboundFieldSource ("{ado.NamaLengkap}")
        .usNoCm.SetUnboundFieldSource ("{ado.nocm}")
        .UsDiagnosa.SetUnboundFieldSource ("{ado.NamaDiagnosa}")
        .usUmur.SetUnboundFieldSource ("{ado.umur}")
        .usAlasan.SetUnboundFieldSource ("{ado.AlasanDirujuk}")
        .usNoKontrol.SetUnboundFieldSource ("{ado.NoKontrol}")
        .usDokter.SetUnboundFieldSource ("{ado.dokter}")
        .usRuangan.SetUnboundFieldSource ("{ado.NamaRuangan}")
        .udTglHasil.SetUnboundFieldSource ("{ado.TglDirujuk}")
        
        '        .PrintOut False
    End With
    Screen.MousePointer = vbHourglass
    With CRViewer1
        .ReportSource = Report
        .ViewReport
        .Zoom 100
    End With
    Screen.MousePointer = vbDefault
    'Unload Me
End Sub

Private Sub Form_Resize()
    CRViewer1.Top = 0
    CRViewer1.Left = 0
    CRViewer1.Height = ScaleHeight
    CRViewer1.Width = ScaleWidth

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmcetakSuratRujukan = Nothing
End Sub
