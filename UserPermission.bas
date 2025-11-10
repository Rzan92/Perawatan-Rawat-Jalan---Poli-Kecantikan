Attribute VB_Name = "UserPermission"
Public Const MF_BYCOMMAND = &H0&
Public Const MF_BYPOSITION = &H400&
Public Declare Function GetMenu Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function GetMenuItemCount Lib "user32" (ByVal hMenu As Long) As Long
Public Declare Function GetMenuItemID Lib "user32" (ByVal hMenu As Long, ByVal nPos As Long) As Long
Public Declare Function GetSubMenu Lib "user32" (ByVal hMenu As Long, ByVal nPos As Long) As Long
Public Declare Function GetMenuString Lib "user32" Alias "GetMenuStringA" (ByVal hMenu As Long, ByVal wIDItem As Long, ByVal lpString As String, ByVal nMaxCount As Long, ByVal wFlag As Long) As Long
'modul GetMenu

'modul GetMenu
Public Function GetMenuText(ByVal hMenu As Long, ByVal wIDItem As Long) As String
Dim c As Long
Dim s As String

    c = GetMenuString(hMenu, wIDItem, vbNullString, 0, MF_BYPOSITION)
    s = String(c + 1, 0)
    c = GetMenuString(hMenu, wIDItem, s, c + 1, MF_BYPOSITION)
    GetMenuText = s
End Function

Public Function getMnuName(indukTeks As String, mnuCaption As String) As String
On Error Resume Next
'Dim mc As Variant
Dim ctl As Control
'Dim mnu As Menu
Dim menuobject As String
Dim mnuinduk As Boolean

    If indukTeks = "" Then
        For Each ctl In MDIUtama.Controls
            If TypeName(ctl) = "Menu" Then
                menuobject = ctl.Caption
                If InStr(1, mnuCaption, menuobject, vbTextCompare) = 1 Then
                'If Replace(UCase(mnuCaption), vbNullChar, "") = UCase(menuobject) Then
                    getMnuName = ctl.Name
                    Exit For
                End If
            End If
        Next
    Else
        mnuinduk = False
        For Each ctl In MDIUtama.Controls
            If TypeName(ctl) = "Menu" Then
                menuobject = ctl.Caption
                If mnuinduk = False And InStr(1, indukTeks, menuobject, vbTextCompare) = 1 And Len(Replace(indukTeks, menuobject, "")) < 6 Then
                'If mnuinduk = False And Replace(UCase(indukTeks), vbNullChar, "") = UCase(menuobject) Then
                    mnuinduk = True
                End If
                If InStr(1, mnuCaption, menuobject, vbTextCompare) = 1 And mnuinduk = True And Len(Replace(mnuCaption, menuobject, "")) < 6 Then
                'If Replace(UCase(mnuCaption), vbNullChar, "") = UCase(menuobject) And mnuinduk = True Then
                    getMnuName = ctl.Name
                    Exit For
                End If
                If InStr(1, mnuCaption, menuobject, vbTextCompare) = 1 And mnuinduk = True And InStr(1, Replace(mnuCaption, menuobject, ""), "+") > 0 Then
                'If Replace(UCase(mnuCaption), vbNullChar, "") = UCase(menuobject) And mnuinduk = True Then
                    getMnuName = ctl.Name
                    Exit For
                End If
            End If
        Next
    End If
End Function

'modul GetMenu

Public Sub MenuToTv(NmAplikasi As String, ByRef frm As Form)
'yayang agus sustian
'2015-02-25
'user permission by Kategory login
On Error Resume Next
Dim mc As Variant
Dim hMenu(1 To 10) As Long
Dim MenuItemsCount(1 To 100) As Long
Dim i As Long
Dim j As Long
Dim k As Long
Dim l As Long
Dim m As Long

Dim a As Long
Dim menuKey As String
Dim menuNm As String

    Set rs = Nothing
    msubRecFO rs, "select * from ObjectForm where modul='" & NmAplikasi & "' and form='" & frm.Name & "'"
    If rs.RecordCount > 0 Then GoTo EnabledDisabled

    With frm.tv
        .Checkboxes = True
        .Nodes.Add , , "Medifirst", "Medifirst"
        hMenu(1) = GetMenu(frm.hWnd)
        
        If hMenu(1) <> 0 Then
            MenuItemsCount(1) = GetMenuItemCount(hMenu(1))
            For i = 0 To MenuItemsCount(1) - 1
                .Nodes.Add "Medifirst", tvwChild, getMnuName("", GetMenuText(hMenu(1), i)), Replace(GetMenuText(hMenu(1), i), "&", "")
                '1
                hMenu(2) = GetSubMenu(hMenu(1), i)
                If hMenu(2) <> 0 Then
                    MenuItemsCount(2) = GetMenuItemCount(hMenu(2))
                    For j = 0 To MenuItemsCount(2) - 1
                        If getMnuName(GetMenuText(hMenu(1), i), GetMenuText(hMenu(2), j)) <> "" Then
                            .Nodes.Add getMnuName("", GetMenuText(hMenu(1), i)), tvwChild, getMnuName(GetMenuText(hMenu(1), i), GetMenuText(hMenu(2), j)), Replace(GetMenuText(hMenu(2), j), "&", "")
                        End If
                '2
                        hMenu(3) = GetSubMenu(hMenu(2), j)
                        If hMenu(3) <> 0 Then
                            MenuItemsCount(3) = GetMenuItemCount(hMenu(3))
                            Dim nmmnu3 As String
                            For k = 0 To MenuItemsCount(3) - 1
                                nmmnu3 = getMnuName(GetMenuText(hMenu(2), j), GetMenuText(hMenu(3), k))
'                                Debug.Print nmmnu3
                                If nmmnu3 <> "" Then
                                    .Nodes.Add getMnuName(GetMenuText(hMenu(1), i), GetMenuText(hMenu(2), j)), tvwChild, nmmnu3, Replace(GetMenuText(hMenu(3), k), "&", "")
                                End If
                '3
                                hMenu(4) = GetSubMenu(hMenu(3), k)
                                If hMenu(4) <> 0 Then
                                    MenuItemsCount(4) = GetMenuItemCount(hMenu(4))
                                    Dim nmmnu4 As String
                                    For l = 0 To MenuItemsCount(4) - 1
                                        nmmnu4 = getMnuName(GetMenuText(hMenu(3), k), GetMenuText(hMenu(4), l))
                                        If nmmnu4 <> "" Then
                                            .Nodes.Add nmmnu3, tvwChild, nmmnu4, Replace(GetMenuText(hMenu(4), l), "&", "")
                                        End If
                '4
                                        hMenu(5) = GetSubMenu(hMenu(4), l)
                                        If hMenu(5) <> 0 Then
                                            MenuItemsCount(5) = GetMenuItemCount(hMenu(5))
                                            Dim nmmnu5 As String
                                            For m = 0 To MenuItemsCount(5) - 1
                                                nmmnu5 = getMnuName(GetMenuText(hMenu(4), l), GetMenuText(hMenu(5), m))
                                                If nmmnu5 <> "" Then
                                                    .Nodes.Add nmmnu4, tvwChild, nmmnu5, Replace(GetMenuText(hMenu(5), m), "&", "")
                                                End If
                                            Next
                                        End If
                                    Next
                                End If
                            Next
                        End If
                    Next
                End If
            Next
        End If
        
        Set rs = Nothing
        msubRecFO rs, "select * from ObjectForm where modul='" & NmAplikasi & "' and form='" & frm.Name & "'"
        If rs.RecordCount = 0 Then
            Dim kunci As String
            Dim ParentKunci As String
            Dim teksCaption As String
            
            For Each lNode In .Nodes
                kunci = .Nodes(lNode.index).key
                If lNode.index = 1 Then
                    ParentKunci = ""
                Else
                    ParentKunci = .Nodes(lNode.index).Parent.key
                End If
                teksCaption = .Nodes(lNode.index).Text
                Set rs = Nothing
                strSQL = "insert into ObjectForm values ('" & NmAplikasi & "','" & frm.Name & "','Menu','" & kunci & "'," & _
                         "'" & teksCaption & "','" & ParentKunci & "'," & lNode.index & ",'1')"
                Call msubRecFO(rs, strSQL)
            Next
            strLoadMenu = True
        End If
        
EnabledDisabled:
        'enabled/disabled menu
        Dim menuobject As String
        Dim ctl As Control
'        Dim i As Integer
'        Dim mc As Variant
'        Dim l As Integer
        Dim strKategoryUser As String
        
        strSQL = "SELECT KdKategoryUser FROM Login WHERE IdPegawai='" & UserID & "'"
        Call msubRecFO(rs, strSQL)
        If rs.RecordCount <> 0 Then
            strKategoryUser = rs(0)
        Else
            Exit Sub
        End If
        
        Set rs = Nothing
        msubRecFO rs, "select * from MapKategoryToObjectForm where Modul='" & NmAplikasi & "' and KdKategoryUser='" & strKategoryUser & "' and form ='" & frm.Name & "' and tipe='Menu'"
        If rs.RecordCount = 0 Then Exit Sub
        For i = 0 To rs.RecordCount - 1
            For Each mc In frm.Controls
                If TypeName(mc) = "Menu" Then
                    Set ctl = frm.Controls(mc.Name)
                    menuobject = ctl.Name
                    If menuobject <> "" Then
                        If InStr(1, menuobject, rs(4), vbTextCompare) = 1 Then
                            If rs(5) = "0" Then
                                ctl.Enabled = False
                                'ctl.Visible = False
                                Exit For
                            Else
                                ctl.Enabled = True
                                Exit For
                            End If
                        End If
                    End If
                End If
            Next
            rs.MoveNext
        Next
    End With
End Sub

Function validasi_str(str As String) As String
'    str = Replace(str, "(", "")
'    str = Replace(str, ")", "")
    str = Replace(str, "'", "")
    
    validasi_str = str
End Function

Public Sub SaveObjectForm(NmAplikasi As String, ByRef frm As Form, tipe As String)
On Error Resume Next
Dim mc As Variant

    strSQL = "select * from ObjectForm where Modul='" & NmAplikasi & "' and form='" & frm.Name & "'"
    Call msubRecFO(rs, strSQL)
    If rs.RecordCount > 0 Then GoTo EnabledDisabled

    strSQL = "select * from ObjectForm_d where   formname='" & frm.Name & "' and modul='" & NmAplikasi & "'"
    Call msubRecFO(rs, strSQL)
    If rs.RecordCount = 0 Then
        strSQL = "insert into ObjectForm_d values ('" & NmAplikasi & "','" & frm.Name & "','" & validasi_str(frm.Caption) & "')"
        Call msubRecFO(rs, strSQL)
    End If
    
    Select Case tipe
        Case "Menu"
            Call MenuToTv(NmAplikasi, MDIUtama)
        Case "CommandButton"
            For Each mc In frm.Controls
                strSQL = ""
                If TypeName(mc) = "CommandButton" Then
                    Set ctl = frm.Controls(mc.Name)
                    menuobject = ctl.Name
                    'If frm.Controls(mc.Name).Visible = True Then
                        Set rs = Nothing
                        strSQL = "insert into ObjectForm values ('" & NmAplikasi & "','" & frm.Name & "','" & TypeName(mc) & "','" & menuobject & "'," & _
                                 "'" & Replace(ctl.Caption, "&", "") & "','',0,'1')"
                        If strSQL <> "" Then Call msubRecFO(rs, strSQL)
                    'End If
'                    Debug.Print ctl.Visible
                End If
            Next
    End Select
    
EnabledDisabled:
    Select Case tipe
         Case "Menu"
            Call MenuToTv(NmAplikasi, MDIUtama)
         Case "CommandButton"
'            Dim menuobject As String
'            Dim ctl As Control
            Dim strKategoryUser As String
            
            strSQL = "SELECT KdKategoryUser FROM Login WHERE IdPegawai='" & UserID & "'"
            Call msubRecFO(rs, strSQL)
            If rs.RecordCount <> 0 Then
                strKategoryUser = rs(0)
            Else
                Exit Sub
            End If
            
            Set rs = Nothing
            msubRecFO rs, "select * from MapKategoryToObjectForm where Modul='" & NmAplikasi & "' and KdKategoryUser='" & strKategoryUser & "' and form ='" & frm.Name & "' and tipe='" & tipe & "'"
            If rs.RecordCount = 0 Then Exit Sub
            For i = 0 To rs.RecordCount - 1
                For Each mc In frm.Controls
                    If TypeName(mc) = "CommandButton" Then
                        Set ctl = frm.Controls(mc.Name)
                        menuobject = ctl.Name
                        If menuobject <> "" Then
                            'If InStr(1, menuobject, rs(4), vbTextCompare) = 1 Then
'                            If UCase(rs(4)) = "CMDSIMPAN" Then
'                                Debug.Print "ASDAS"
'                            End If
'                            If UCase(menuobject) = "CMDSIMPAN" Then
'                                Debug.Print "ASDAS"
'                            End If
                            If UCase(menuobject) = UCase(rs(4)) Then
                                
                                If rs(5) = "0" Then
                                    ctl.Enabled = False
                                    Exit For
                                Else
                                    ctl.Enabled = True
                                    Exit For
                                End If
                            End If
                        End If
                    End If
                Next
                rs.MoveNext
            Next
    End Select
End Sub

