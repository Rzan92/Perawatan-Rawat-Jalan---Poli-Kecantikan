VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCetakHistoryStokNonMedis 
   Caption         =   "Cetak Laporan History Stok Non Medis"
   ClientHeight    =   6945
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5790
   Icon            =   "frmCetakHistoryStokNonMedis.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6945
   ScaleWidth      =   5790
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   2895
      Left            =   0
      TabIndex        =   2
      Top             =   720
      Visible         =   0   'False
      Width           =   4695
      Begin VB.Frame Frame2 
         Height          =   2655
         Left            =   120
         TabIndex        =   3
         Top             =   120
         Width           =   4455
         Begin VB.ComboBox cboPrinter 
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
            Left            =   120
            TabIndex        =   8
            Top             =   480
            Width           =   4215
         End
         Begin VB.TextBox txtJumlah 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   120
            TabIndex        =   7
            Text            =   "1"
            Top             =   1200
            Width           =   1215
         End
         Begin VB.Frame Frame3 
            Height          =   855
            Left            =   120
            TabIndex        =   4
            Top             =   1680
            Width           =   4215
            Begin VB.CommandButton cmdPrint 
               Caption         =   "&Print..."
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   1560
               TabIndex        =   6
               Top             =   240
               Width           =   1215
            End
            Begin VB.CommandButton cmdTutup 
               Caption         =   "Tutu&p"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   2880
               TabIndex        =   5
               Top             =   240
               Width           =   1215
            End
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Jumlah Cetak"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label Label2 
            Caption         =   "Pilih Printer"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   240
            Width           =   1215
         End
      End
   End
   Begin VB.CommandButton cmdCetak 
      Caption         =   "&Cetak"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   840
      TabIndex        =   1
      Top             =   360
      Width           =   855
   End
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
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "frmCetakHistoryStokNonMedis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New cr_HistoryStokNonMedis
Public NamaR As String

Private Sub cmdCetak_Click()
    Frame1.Visible = True
    
    For Each prn In Printers
        cboPrinter.AddItem prn.DeviceName
        If (cboPrinter.Text = "") Then cboPrinter.Text = PrinterName
    Next

    PrinterName = ""

End Sub

Private Sub cmdPrint_Click()
Dim i As Integer
    PrinterName = cboPrinter.Text
    jmlPrint = txtJumlah.Text
    
        For i = 1 To jmlPrint
                strDeviceName = PrinterName
                Report.SelectPrinter "Winspool", strDeviceName, "Ne00:"
                Report.PrintOut False
                Screen.MousePointer = vbDefault
        Next i
    Frame1.Visible = False
    cboPrinter.Text = ""
    txtJumlah.Text = "1"
End Sub

Private Sub cmdTutup_Click()
    Frame1.Visible = False
End Sub

Private Sub Form_Load()
    Screen.MousePointer = vbHourglass
    Me.WindowState = 2

    Dim adocomd As New ADODB.Command

    Me.WindowState = 2
    Screen.MousePointer = vbHourglass
    Set dbcmd = New ADODB.Command
    Set dbcmd.ActiveConnection = dbConn

    Me.Caption = "Medifirst2000 - Cetak Laporan Saldo Barang Non Medis"
    Set Report = New cr_HistoryStokNonMedis

    dbcmd.CommandText = strSQL
    dbcmd.CommandType = adCmdText
    With Report
        .Database.AddADOCommand dbConn, dbcmd

        .Text1.SetText strNNamaRS
        .Text2.SetText strNAlamatRS & ", " & strNKotaRS & " - " & strNKodepos & " Telp. " & strNTeleponRS
        .Text3.SetText strWebsite & ", " & strEmail
        .txtPeriode.SetText Format(frmLaporanHistoryStokNonMedis.dtpAwal.Value, "dd MMMM yyyy") & " - " & Format(frmLaporanHistoryStokNonMedis.dtpAkhir.Value, "dd MMMM yyyy")
        
        .txtRuangan.SetText NamaR
        .txtNamaBarang.SetText strNamaBarang
        .udtTglStok.SetUnboundFieldSource ("{ado.TglInput}")
        .usNoResep.SetUnboundFieldSource ("{ado.NoTransaksi}")
        .usSaldoAwal.SetUnboundFieldSource ("{ado.SaldoAwal}")
        .unJmlMasuk.SetUnboundFieldSource ("{ado.JmlMasuk}")
        .unJmlKeluar.SetUnboundFieldSource ("{ado.JmlKeluar}")
        .usSaldoAkhir.SetUnboundFieldSource ("{ado.SaldoAkhir}")
        .usKet.SetUnboundFieldSource ("{ado.Transaksi}")
        .usDeskripsi.SetUnboundFieldSource ("{ado.Keterangan}")
        .usUpdater.SetUnboundFieldSource ("{ado.Petugas}")
    End With
    
    Screen.MousePointer = vbHourglass
    If vLaporan = "view" Then
        With CRViewer1
            .ReportSource = Report
            .ViewReport
            .Zoom (100)
        End With
    Else
        Report.PrintOut False
        Unload Me
    End If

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
    Set frmCetakHistoryStokNonMedis = Nothing
End Sub
