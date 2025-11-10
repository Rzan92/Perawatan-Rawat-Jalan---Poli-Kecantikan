VERSION 5.00
Object = "{D27CDB6B-AE6D-11CF-96B8-444553540000}#1.0#0"; "Flash8.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMaintenanceOrder 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Medifirst2000 - Maintenance Order"
   ClientHeight    =   6750
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13110
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMaintenanceOrder.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "frmMaintenanceOrder.frx":0CCA
   ScaleHeight     =   6750
   ScaleWidth      =   13110
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   960
      Width           =   13095
      Begin VB.TextBox txtKeterangan 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   7560
         TabIndex        =   19
         Top             =   480
         Visible         =   0   'False
         Width           =   5415
      End
      Begin VB.TextBox txtNoOrder 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   240
         TabIndex        =   12
         Top             =   480
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpTglOrder 
         Height          =   330
         Left            =   1920
         TabIndex        =   0
         Top             =   480
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd MMM yyyy HH:mm"
         Format          =   133496835
         UpDown          =   -1  'True
         CurrentDate     =   37760
      End
      Begin MSDataListLib.DataCombo dcRuanganTujuan 
         Height          =   330
         Left            =   4320
         TabIndex        =   1
         Top             =   480
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin VB.Label Label4 
         Caption         =   "Ruangan Tujuan"
         Height          =   255
         Left            =   7560
         TabIndex        =   18
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label3 
         Caption         =   "Ruangan Tujuan"
         Height          =   255
         Left            =   4320
         TabIndex        =   15
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Tgl Order"
         Height          =   255
         Left            =   1920
         TabIndex        =   14
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "No Order"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   1095
      End
   End
   Begin MSDataGridLib.DataGrid dgAset 
      Height          =   2535
      Left            =   2400
      TabIndex        =   10
      Top             =   -1800
      Visible         =   0   'False
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   4471
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      HeadLines       =   2
      RowHeight       =   16
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1057
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         AllowRowSizing  =   0   'False
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   0
      TabIndex        =   6
      Top             =   5880
      Width           =   13095
      Begin VB.CommandButton cmdSimpan 
         Caption         =   "&Simpan"
         Height          =   495
         Left            =   9480
         TabIndex        =   3
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdTutup 
         Caption         =   "Tutu&p"
         Height          =   495
         Left            =   11280
         TabIndex        =   4
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame8 
      Height          =   3975
      Left            =   0
      TabIndex        =   5
      Top             =   1920
      Width           =   13095
      Begin MSDataListLib.DataCombo dcPelayananRS 
         Height          =   330
         Left            =   8040
         TabIndex        =   16
         Top             =   480
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcStatusOrder 
         Height          =   330
         Left            =   2760
         TabIndex        =   9
         Top             =   600
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcKategoryInfrastruktur 
         Height          =   330
         Left            =   7320
         TabIndex        =   8
         Top             =   1680
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
      End
      Begin VB.TextBox txtIsi 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   3720
         TabIndex        =   7
         Top             =   1680
         Visible         =   0   'False
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid fgData 
         Height          =   3615
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   6376
         _Version        =   393216
         FixedCols       =   0
         FocusRect       =   2
         HighLight       =   2
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin ShockwaveFlashObjectsCtl.ShockwaveFlash Flash1 
      Height          =   975
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   1800
      _cx             =   3175
      _cy             =   1720
      FlashVars       =   ""
      Movie           =   ""
      Src             =   ""
      WMode           =   "Window"
      Play            =   -1  'True
      Loop            =   -1  'True
      Quality         =   "High"
      SAlign          =   ""
      Menu            =   0   'False
      Base            =   ""
      AllowScriptAccess=   ""
      Scale           =   "ShowAll"
      DeviceFont      =   0   'False
      EmbedMovie      =   0   'False
      BGColor         =   ""
      SWRemote        =   ""
      MovieData       =   ""
      SeamlessTabbing =   -1  'True
      Profile         =   0   'False
      ProfileAddress  =   ""
      ProfilePort     =   0
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   0
      Picture         =   "frmMaintenanceOrder.frx":1994
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image2 
      Height          =   945
      Left            =   11280
      Picture         =   "frmMaintenanceOrder.frx":4355
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1875
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   1800
      Picture         =   "frmMaintenanceOrder.frx":50DD
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12015
   End
End
Attribute VB_Name = "frmMaintenanceOrder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tempStatusTampil As Boolean
Dim subJenisHargaNetto  As Integer

Private Sub CmdSimpan_Click()
Dim i As Integer
On Error GoTo hell
    If Periksa("datacombo", dcRuanganTujuan, "Ruangan tujuan kosong") = False Then Exit Sub
    If fgData.TextMatrix(1, 0) = "" Then
        MsgBox "Data barang yang akan dioder masih kosong", vbExclamation, "Validasi"
        fgData.SetFocus
        Exit Sub
    End If
    
    If sp_StrukOrder() = False Then Exit Sub
    strSQL = "select * from MaintenanceOrder_D where NoOrder='" & txtNoOrder.Text & "'"
    Call msubRecFO(rs, strSQL)
    If rs.RecordCount = 0 Then
        strSQL = "insert into MaintenanceOrder_D values ('" & txtNoOrder.Text & "','" & txtKeterangan.Text & "','0')"
        Call msubRecFO(rsa, strSQL)
    Else
        strSQL = "Update MaintenanceOrder_D set KeteranganOrder ='" & txtKeterangan.Text & "' where NoOrder='" & txtNoOrder.Text & "'"
        Call msubRecFO(rsa, strSQL)
    End If

    For i = 1 To fgData.Rows - 2
        With fgData
            If .TextMatrix(i, 0) <> "" Then
                If sp_MaintenanceOrder(.TextMatrix(i, 7), .TextMatrix(i, 8), .TextMatrix(i, 0), .TextMatrix(i, 1), .TextMatrix(i, 2), .TextMatrix(i, 9), .TextMatrix(i, 6), "A") = False Then Exit Sub
            End If
        End With
    Next i
    MsgBox "No Order : " & txtNoOrder.Text & " berhasil terkirim", vbInformation, "Informasi"
    Call subKosong
    
Exit Sub
hell:
    msubPesanError
End Sub

Private Function sp_StrukOrder() As Boolean
On Error GoTo errLoad
    sp_StrukOrder = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoOrder", adChar, adParamInput, 10, IIf(Trim(txtNoOrder.Text) = "", Null, Trim(txtNoOrder.Text)))
        .Parameters.Append .CreateParameter("TglOrder", adDate, adParamInput, , Format(dtpTglOrder.Value, "yyyy/MM/dd HH:mm:ss"))
        .Parameters.Append .CreateParameter("KdRuangan", adChar, adParamInput, 3, mstrKdRuangan)
        .Parameters.Append .CreateParameter("KdRuanganTujuan", adChar, adParamInput, 3, dcRuanganTujuan.BoundText)
        .Parameters.Append .CreateParameter("KdSupplier", adChar, adParamInput, 4, Null)
        .Parameters.Append .CreateParameter("IdUser", adChar, adParamInput, 10, strIDPegawaiAktif)
        .Parameters.Append .CreateParameter("TglJatuhTempo", adDate, adParamInput, , Null)
        .Parameters.Append .CreateParameter("OutputNoOrder", adChar, adParamOutput, 10, Null)
    
        .ActiveConnection = dbConn
        .CommandText = "dbo.Add_StrukOrder"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data struk order", vbCritical, "Validasi"
            sp_StrukOrder = False
        Else
            txtNoOrder.Text = .Parameters("OutputNoOrder").Value
            mstrNoOrder = txtNoOrder.Text
        End If
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing
Exit Function
errLoad:
    Call msubPesanError(" sp_StrukOrder")
    sp_StrukOrder = False
End Function

Private Function sp_MaintenanceOrder(f_KdStatusOrder As String, f_KdPelayananRS As String, f_NoRegister As String, f_KdBarang As String, _
                                     f_NmBarang As String, f_KdKategoryInfrastruktur As String, f_KeteranganLainnya As String, f_Status As String) As Boolean
On Error GoTo hell
    sp_MaintenanceOrder = True
    Set dbcmd = New ADODB.Command
    With dbcmd
        .Parameters.Append .CreateParameter("return_value", adInteger, adParamReturnValue, , Null)
        .Parameters.Append .CreateParameter("NoOrder", adChar, adParamInput, 10, Trim(txtNoOrder.Text))
        .Parameters.Append .CreateParameter("KdStatusOrder", adTinyInt, adParamInput, , f_KdStatusOrder)
        .Parameters.Append .CreateParameter("KdPelayanan", adChar, adParamInput, 6, f_KdPelayananRS)
        .Parameters.Append .CreateParameter("NoRegister", adVarChar, adParamInput, 15, f_NoRegister)
        .Parameters.Append .CreateParameter("KdBarang", adVarChar, adParamInput, 9, f_KdBarang)
        .Parameters.Append .CreateParameter("NamaBarang", adVarChar, adParamInput, 75, f_NmBarang)
        .Parameters.Append .CreateParameter("KdKategoryInfrastruktur", adTinyInt, adParamInput, , f_KdKategoryInfrastruktur)
        .Parameters.Append .CreateParameter("KeteranganLainnya", adVarChar, adParamInput, 100, f_KeteranganLainnya)
        .Parameters.Append .CreateParameter("NoRiMaintenance", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("NoRiSchedule", adChar, adParamInput, 10, Null)
        .Parameters.Append .CreateParameter("Status", adChar, adParamInput, 1, f_Status)
    
        .ActiveConnection = dbConn
        .CommandText = "dbo.AUD_MaintenanceOrder"
        .CommandType = adCmdStoredProc
        .Execute
        
        If .Parameters("return_value").Value <> 0 Then
            MsgBox "Ada kesalahan dalam penyimpanan data", vbCritical, "Validasi"
            sp_MaintenanceOrder = False
        End If
    End With
    Call deleteADOCommandParameters(dbcmd)
    Set dbcmd = Nothing
Exit Function
hell:
    sp_MaintenanceOrder = False
    Call msubPesanError
End Function

Private Sub cmdTutup_Click()
    Unload Me
End Sub

Private Sub dcKategoryInfrastruktur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then dcKategoryInfrastruktur.Visible = False: fgData.SetFocus: fgData.Col = 5
End Sub

Private Sub dcKategoryInfrastruktur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        fgData.TextMatrix(fgData.Row, 5) = dcKategoryInfrastruktur.Text
        fgData.TextMatrix(fgData.Row, 9) = dcKategoryInfrastruktur.BoundText
        fgData.SetFocus
        fgData.Col = 6
    End If
End Sub

Private Sub dcKategoryInfrastruktur_LostFocus()
    dcKategoryInfrastruktur.Visible = False
End Sub

Private Sub dcPelayananRS_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then dcPelayananRS.Visible = False: fgData.SetFocus: fgData.Col = 4
End Sub

Private Sub dcPelayananRS_KeyPress(KeyAscii As Integer)
On Error GoTo hell
    If KeyAscii = 13 Then
        If dcPelayananRS.MatchedWithList = True Then fgData.SetFocus: fgData.Col = 5: Call subLoadDataCombo(dcKategoryInfrastruktur)
        strSQL = "Select KdPelayananRS, NamaPelayanan From V_DeskripsiMaintenance Where NamaPelayanan like '%" & dcPelayananRS.Text & "%' And StatusEnabled=1"
        Call msubRecFO(dbRst, strSQL)
        If dbRst.EOF = True Then Exit Sub
        dcPelayananRS.BoundText = dbRst(0).Value
        dcPelayananRS.Text = dbRst(1).Value
        
        fgData.TextMatrix(fgData.Row, 4) = dcPelayananRS.Text
        fgData.TextMatrix(fgData.Row, 8) = dcPelayananRS.BoundText
    End If
Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub dcPelayananRS_LostFocus()
    dcPelayananRS.Visible = False
End Sub

Private Sub dcRuanganTujuan_KeyPress(KeyAscii As Integer)
On Error GoTo hell
    If KeyAscii = 13 Then
        If dcRuanganTujuan.MatchedWithList = True Then fgData.SetFocus
        strSQL = "Select KdRuangan,NamaRuangan From Ruangan Where NamaRuangan like '%" & dcRuanganTujuan.Text & "%' And StatusEnabled=1"
        Call msubRecFO(dbRst, strSQL)
        If dbRst.EOF = True Then Exit Sub
        dcRuanganTujuan.BoundText = dbRst(0).Value
        dcRuanganTujuan.Text = dbRst(1).Value
    End If
Exit Sub
hell:
    Call msubPesanError
End Sub

Private Sub dcStatusOrder_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then dcStatusOrder.Visible = False: fgData.SetFocus: fgData.Col = 3
End Sub

Private Sub dcStatusOrder_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        fgData.TextMatrix(fgData.Row, 3) = dcStatusOrder.Text
        fgData.TextMatrix(fgData.Row, 7) = dcStatusOrder.BoundText
        fgData.SetFocus
        fgData.Col = 4
        Call subLoadDataCombo(dcPelayananRS)
    End If
End Sub

Private Sub dcStatusOrder_LostFocus()
    dcStatusOrder.Visible = False
End Sub

Private Sub dgAset_Click()
WheelHook.WheelUnHook
        Set MyProperty = dgAset
        WheelHook.WheelHook dgAset
End Sub

Private Sub dgAset_DblClick()
On Error GoTo errLoad
    tempStatusTampil = True
    If dgAset.ApproxCount = 0 Then Exit Sub
    With dgAset
        fgData.TextMatrix(fgData.Row, 0) = .Columns("NoRegisterAsset")
        fgData.TextMatrix(fgData.Row, 1) = .Columns("KdBarang")
        fgData.TextMatrix(fgData.Row, 2) = .Columns("Nama Barang")
        dgAset.Visible = False
        fgData.Col = 3
        Call subLoadDataCombo(dcStatusOrder)
    End With
    tempStatusTampil = False
Exit Sub
errLoad:
End Sub

Private Sub dgAset_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call dgAset_DblClick
End If
End Sub



Private Sub dtpTglOrder_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then dcRuanganTujuan.SetFocus
End Sub

Private Sub fgData_DblClick()
    Call fgData_KeyDown(13, 0)
End Sub

Private Sub fgData_KeyDown(KeyCode As Integer, Shift As Integer)
Dim i As Integer
    Select Case KeyCode
        Case 13
            If fgData.Col = fgData.Cols - 1 Then
                If fgData.TextMatrix(fgData.Row, 2) <> "" Then
                    If fgData.TextMatrix(fgData.Rows - 1, 2) <> "" Then fgData.Rows = fgData.Rows + 1
                    fgData.Row = fgData.Rows - 1
                    fgData.Col = 1
                Else
                    fgData.Col = 1
                End If
            Else
                For i = 0 To fgData.Cols - 2
                    If fgData.Col = fgData.Cols - 1 Then Exit For
                    fgData.Col = fgData.Col + 1
                    If fgData.ColWidth(fgData.Col) > 0 Then Exit For
                Next i
            End If
            fgData.SetFocus
            
            If fgData.Col > 7 Then
               fgData.Rows = fgData.Rows + 1
               fgData.Row = fgData.Rows - 1
               fgData.Col = 0
               fgData.SetFocus
            End If
            
        Case 27
            dgAset.Visible = False
            
        Case vbKeyDelete
            With fgData
                If .Row = .Rows Then Exit Sub
                If .Row = 0 Then Exit Sub
                
                If .Rows = 2 Then
                    For i = 0 To .Cols - 1
                        .TextMatrix(1, i) = ""
                    Next i
                    Exit Sub
                Else
                    .RemoveItem .Row
                End If
            End With
            
    End Select
End Sub

Private Sub fgData_KeyPress(KeyAscii As Integer)
On Error GoTo errLoad

    txtIsi.Text = ""
    If Not (KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ Or KeyAscii = 32 Or KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = vbKeySpace Or KeyAscii = Asc(".")) Then
        KeyAscii = 0
        Exit Sub
    End If
            
    Select Case fgData.Col
'        Case 0 'No.Register Barang/Aset
'            txtIsi.MaxLength = 0
'            Call subLoadText
'            txtIsi.Text = Chr(KeyAscii)
'            txtIsi.SelStart = Len(txtIsi.Text)
            
        Case 2 'Nama Barang/Aset
            txtIsi.MaxLength = 0
            Call subLoadText
            txtIsi.Text = Chr(KeyAscii)
            txtIsi.SelStart = Len(txtIsi.Text)
        
        Case 3 'Status Order
            Call subLoadDataCombo(dcStatusOrder)
    
        Case 4 'Deskripsi Maintenance/ Pelayanan RS
            Call subLoadDataCombo(dcPelayananRS)
            
        Case 5 'Kategory Barang/ Aset (Infrastruktur)
            Call subLoadDataCombo(dcKategoryInfrastruktur)
            
        Case 6 'Keterangan Lainnya
            txtIsi.MaxLength = 0
            Call subLoadText
            txtIsi.Text = Chr(KeyAscii)
            txtIsi.SelStart = Len(txtIsi.Text)
             
    End Select
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub Form_Load()
On Error GoTo errLoad

    Call centerForm(Me, MDIUtama)
   Call PlayFlashMovie(Me)
    dtpTglOrder.Value = Format(Now, "yyyy/MMM/dd HH:mm:ss")
    Call subSetGrid
    Call subLoadDcSource
    tempStatusTampil = False
  
Exit Sub
errLoad:
    Call msubPesanError
End Sub
Private Sub subLoadText()
Dim i As Integer
    txtIsi.Left = fgData.Left
    For i = 0 To fgData.Col - 1
        txtIsi.Left = txtIsi.Left + fgData.ColWidth(i)
    Next i
    txtIsi.Visible = True
    txtIsi.Top = fgData.Top - 7
    
    For i = 0 To fgData.Row - 1
        txtIsi.Top = txtIsi.Top + fgData.RowHeight(i)
    Next i
    
    If fgData.TopRow > 1 Then
        txtIsi.Top = txtIsi.Top - ((fgData.TopRow - 1) * fgData.RowHeight(1))
    End If
    
    txtIsi.Width = fgData.ColWidth(fgData.Col)
    txtIsi.Height = fgData.RowHeight(fgData.Row)
    
    txtIsi.Visible = True
    txtIsi.SelStart = Len(txtIsi.Text)
    txtIsi.SetFocus
End Sub

Private Sub txtIsi_Change()
On Error GoTo errLoad
Dim i As Integer
Dim sKdRuangan As String

    If dcRuanganTujuan.BoundText = "" Then
        sKdRuangan = mstrKdRuangan
    Else
        sKdRuangan = dcRuanganTujuan.BoundText
    End If
    Select Case fgData.Col
        Case 2 'No.Register Barang/Aset
             If tempStatusTampil = True Then Exit Sub
                
                strSQL = "SELECT  KdBarang,[Nama Barang], DetailJenisBarang AS [Jenis Barang],NoRegisterAsset FROM V_CariBarangNonMedis " & _
                         " WHERE kdruangan='" & mstrKdRuangan & "' AND [Nama Barang] LIKE '%" & txtIsi.Text & "%'" & _
                         " ORDER BY [Nama Barang]"
                Call msubRecFO(rs, strSQL)
                Set dgAset.DataSource = rs
                With dgAset
                    .Columns("KdBarang").Width = 1200
                    .Columns("Nama Barang").Width = 2900
                    .Columns("Jenis Barang").Width = 1440
                    .Columns("NoRegisterAsset").Width = 0
        
                    .Top = Frame8.Top + txtIsi.Top + txtIsi.Height
                    .Left = Frame8.Left + txtIsi.Left
                    .Visible = True
            End With

      
        Case Else
            dgAset.Visible = False
            Exit Sub
    End Select
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub
Private Sub subLoadDataCombo(s_DcName As Object)
Dim i As Integer
    s_DcName.Left = fgData.Left
    For i = 0 To fgData.Col - 1
        s_DcName.Left = s_DcName.Left + fgData.ColWidth(i)
    Next i
    s_DcName.Visible = True
    s_DcName.Top = fgData.Top - 7
    
    For i = 0 To fgData.Row - 1
        s_DcName.Top = s_DcName.Top + fgData.RowHeight(i)
    Next i
    
    If fgData.TopRow > 1 Then
        s_DcName.Top = s_DcName.Top - ((fgData.TopRow - 1) * fgData.RowHeight(1))
    End If
    
    s_DcName.Width = fgData.ColWidth(fgData.Col)
    s_DcName.Height = fgData.RowHeight(fgData.Row)
    
    s_DcName.Visible = True
    s_DcName.SetFocus
End Sub

Private Sub txtIsi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then If dgAset.Visible = True Then If dgAset.ApproxCount > 0 Then dgAset.SetFocus
End Sub

Private Sub txtIsi_KeyPress(KeyAscii As Integer)
Dim i As Integer
On Error GoTo errLoad
    If KeyAscii = 13 Then
        Select Case fgData.Col
            Case 0
                If dgAset.Visible = True Then
                    dgAset.SetFocus
                    Exit Sub
                Else
                    fgData.SetFocus
                    fgData.Col = 1
                End If
            
            Case 6
                fgData.TextMatrix(fgData.Row, 6) = Trim(txtIsi.Text)
                fgData.SetFocus
                If fgData.TextMatrix(fgData.Rows - 1, 2) = "" Then
                    fgData.Row = fgData.Rows - 1
                    fgData.Col = 0
                Else
                    fgData.SetFocus
                    fgData.Rows = fgData.Rows + 1
                    fgData.Row = fgData.Row + 1
                    fgData.Col = 0
                End If
        End Select
                        
        txtIsi.Visible = False
                        
        If fgData.RowPos(fgData.Row) >= fgData.Height - 360 Then
            fgData.SetFocus
            SendKeys "{DOWN}"
            Exit Sub
        End If
        
    ElseIf KeyAscii = 27 Then
        txtIsi.Visible = False
        dgAset.Visible = False
        fgData.SetFocus
    End If

    If fgData.Col = 4 Then
        If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9 Or KeyAscii = vbKeyBack Or KeyAscii = Asc(",")) Then KeyAscii = 0
    End If
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub txtIsi_LostFocus()
    txtIsi.Visible = False
End Sub

Private Sub subLoadDcSource()
On Error GoTo errLoad

    strSQL = "SELECT KdStatusOrder, StatusOrder From StatusOrder WHERE (StatusEnabled = '1')"
    Call msubDcSource(dcStatusOrder, rs, strSQL)
    
    strSQL = "SELECT KdKategoryInfrastruktur, KategoryInfrastruktur From KategoryInfrastruktur WHERE (StatusEnabled = 1)"
    Call msubDcSource(dcKategoryInfrastruktur, rs, strSQL)

    strSQL = "SELECT KdPelayananRS, NamaPelayanan From V_DeskripsiMaintenance"
    Call msubDcSource(dcPelayananRS, rs, strSQL)
    
    strSQL = "SELECT KdRuangan,NamaRuangan From Ruangan WHERE (StatusEnabled = 1) and kdruangan='151'"
    Call msubDcSource(dcRuanganTujuan, rs, strSQL)
    
Exit Sub
errLoad:
    Call msubPesanError
End Sub

Private Sub subSetGrid()
    With fgData
        .Clear
        .Rows = 2
        .Cols = 10
        .RowHeight(0) = 600
        
        .TextMatrix(0, 0) = "No.Register Barang/Aset"
        .TextMatrix(0, 1) = "KdBarang"
        .TextMatrix(0, 2) = "Nama Barang / Aset"
        .TextMatrix(0, 3) = "Status Order"
        .TextMatrix(0, 4) = "Deskripsi Maintenance"
        .TextMatrix(0, 5) = "Kategory Barang/ Aset"
        .TextMatrix(0, 6) = "Keterangan Lainnya"
        .TextMatrix(0, 7) = "KdStatusOrder"
        .TextMatrix(0, 8) = "KdPelayananRS"
        .TextMatrix(0, 9) = "KdKategoryInfrastruktur"
        
    
        .ColWidth(0) = 1500
        .ColWidth(1) = 0
        .ColWidth(2) = 2800
        .ColWidth(3) = 1500
        .ColWidth(4) = 2500
        .ColWidth(5) = 2000
        .ColWidth(6) = 2500
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
        
    End With
End Sub

Sub subKosong()
    txtNoOrder.Text = ""
    dtpTglOrder.Value = Now
    dcRuanganTujuan.Text = ""
    Call subSetGrid
End Sub

