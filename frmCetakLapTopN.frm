VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakLapTopN 
   Caption         =   "Medifirst2000 - Cetak Laporan Fast and Slow Moving"
   ClientHeight    =   6240
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6240
   ScaleWidth      =   5880
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5895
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
Attribute VB_Name = "frmCetakLapTopN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Report As New cr_LapTopN
Public strJml As String

Private Sub Form_Load()
    On Error GoTo errLoad
    Dim adocomd As New ADODB.Command

    strJml = frmLapTopN.txtBanyak.Text
    
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2
    
        adocomd.ActiveConnection = dbConn
        adocomd.CommandText = "SELECT top (" & strJml & ") KdDiagnosa,NamaDiagnosa, SUM(JumlahPasien) AS Jumlah " & _
                              " From V_DiagnosaTopTenRuanganNew GROUP BY NamaDiagnosa, KdDiagnosa, KdRuangan " & _
                              " HAVING (KdRuangan = '" & mstrKdRuangan & "') ORDER BY Jumlah DESC"
    
    Set dbRst = Nothing
    dbRst.Open strSQL, dbConn, adOpenForwardOnly, adLockReadOnly

        adocomd.CommandType = adCmdText
        Report.Database.AddADOCommand dbConn, adocomd

    With Report
        .txtNamaRS.SetText strNNamaRS
        .txtAlamat.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & "  Telp. " & strNTeleponRS
        .txtAlamat2.SetText strWebsite & ", " & strEmail
        .txtJudul.SetText "LAPORAN DIAGNOSA TOP" & " " & frmLapTopN.txtBanyak.Text
         
        .usKdDiagnosa.SetUnboundFieldSource ("{ado.KdDiagnosa}")
        .usNamaDiagnosa.SetUnboundFieldSource ("{ado.NamaDiagnosa}")
        .usJumlah.SetUnboundFieldSource ("{ado.Jumlah}")

    End With
    Screen.MousePointer = vbDefault

    If vLaporan = "view" Then
        With CRViewer1
            .ReportSource = Report
            .Zoom 1
            .ViewReport
        End With
    Else
        Report.PrintOut False
        Unload Me
    End If

    Exit Sub
errLoad:
    Screen.MousePointer = vbDefault
    Call msubPesanError
    Unload Me
End Sub

Private Sub Form_Resize()
    CRViewer1.Top = 0
    CRViewer1.Left = 0
    CRViewer1.Height = ScaleHeight
    CRViewer1.Width = ScaleWidth
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmCetakLapTopN = Nothing
End Sub

