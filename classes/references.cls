Attribute VB_Name = "references"
Attribute VB_Base = "0{F3FFAC6C-2D51-4A63-9152-322BF08F36CE}{B476382C-E5CE-4BE9-8B33-ADD925D3FB35}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
'Public DLOG_LIM_FILE_Clicked As Boolean
Option Explicit
Private Sub browse_dlog_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="LTX Datalog File (*.dlog),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        references.ltx_dlog_path.value = strFileToOpen
    End If

End Sub

Private Sub browse_limfile_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="Datatool Exported Limits File (*.lim),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        references.dtool_limfile_path.value = strFileToOpen
    End If

End Sub

Private Sub browse_stdf_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="STDF File (*.STDF),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        references.stdf_path.value = strFileToOpen
    End If

End Sub

Private Sub cancel_button_Click()

    parser_main.use_reference.value = False
    references.Hide

End Sub

Private Sub CommandButton2_Click()

    Dim msg As String

    msg = "Select from the four choices. The chosen option will be the source of the testnames that the parser will search for " _
            & "in the LTX program. "
    
    MsgBox msg, vbInformation, "Test List Source Help"

End Sub

Private Sub dlog_file_option_Click()

    If references.dlog_file_option.value = True Then
  
        references.ltx_dlog_path.Enabled = True
        references.ltx_dlog_path.BackStyle = fmBackStyleOpaque
        
        references.stdf_path.Enabled = False
        references.stdf_path.BackStyle = fmBackStyleTransparent
        
        references.dtool_limfile_path.Enabled = False
        references.dtool_limfile_path.BackStyle = fmBackStyleTransparent
        
        references.browse_limfile.Enabled = False
        references.browse_dlog.Enabled = True
        references.browse_stdf.Enabled = False
        references.patch_stdf.Enabled = False
        
        references.browse_dlog.ForeColor = vbCyan
        
    End If


End Sub

Private Sub dtool_limfile_option_Click()
    
    Dim msg As String
    If DLOG_LIM_FILE_Clicked = False Then
            msg = "You can now use your STDF as the test list source and directly patch it with the extracted limits immediately after parsing. Kindly check the new option."
            MsgBox msg, vbInformation, "Test List Source: STDF Option"
            DLOG_LIM_FILE_Clicked = True
    End If

    If references.dtool_limfile_option.value = True Then
    
        references.dtool_limfile_path.Enabled = True
        references.dtool_limfile_path.BackStyle = fmBackStyleOpaque
        
        references.stdf_path.Enabled = False
        references.stdf_path.BackStyle = fmBackStyleTransparent
        
        references.ltx_dlog_path.Enabled = False
        references.ltx_dlog_path.BackStyle = fmBackStyleTransparent
        
        references.browse_limfile.Enabled = True
        references.browse_dlog.Enabled = False
        references.browse_stdf.Enabled = False
        references.patch_stdf.Enabled = False
        
        references.browse_limfile.ForeColor = vbCyan
        
    End If

End Sub

Private Sub stdf_option_Click()

    If references.stdf_option.value = True Then
    
        references.stdf_path.Enabled = True
        references.stdf_path.BackStyle = fmBackStyleOpaque
        
        references.dtool_limfile_path.Enabled = False
        references.dtool_limfile_path.BackStyle = fmBackStyleTransparent
        
        references.ltx_dlog_path.Enabled = False
        references.ltx_dlog_path.BackStyle = fmBackStyleTransparent
        
        references.browse_stdf.Enabled = True
        references.patch_stdf.Enabled = True
        references.browse_dlog.Enabled = False
        references.browse_limfile.Enabled = False
        
        references.browse_stdf.ForeColor = vbCyan
        
    End If

End Sub

Private Sub ok_button_Click()

    Dim i As Integer

'    If references.reference_sheet_option.value = True Then
'        If MsgBox("Is your test list in the 'Reference' sheet generated from an ADGT-Converted STDF file, e.g. testnames similar to: " & vbCrLf & vbCrLf & "123.45 TESTNAME [UNIT] ?" & vbCrLf & vbCrLf & "If not, and your test names exactly match those in your test program, select No.", vbYesNo + vbDefaultButton2, "Verify Source of Test List") = vbNo Then
'            GT_STDF = False
'        Else
'            GT_STDF = True
'        End If
'    End If
    
    If references.dtool_limfile_option = True And references.dtool_limfile_path = "" Then
        MsgBox "Please browse for the correct datatool limit file.", vbExclamation, "No file selected"
    ElseIf references.dlog_file_option = True And references.ltx_dlog_path = "" Then
        MsgBox "Please browse for the correct LTX dlog file.", vbExclamation, "No file selected."
    ElseIf references.stdf_option = True And references.stdf_path = "" Then
        MsgBox "Please browse for a valid STDF file.", vbExclamation, "No file selected"
    Else
        
        If references.dtool_limfile_option.value = True Then
            Call Parse_Dtool_LimFile
            If IsVarArrayEmpty(TEST_LIST) = False Then
                test_list_log.output_box.value = "" 'clear the contents first
                'Post test_list_log.output_box, vbCrLf & "TNUM" & Chr(9) & "TEST NAME" & Chr(9) & Chr(9) & "TEST UNIT" & vbCrLf, False
                For i = 0 To UBound(TEST_LIST)
'                    If Len(TEST_LIST(i)) < 40 Then
'                        Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i) & Chr(9) & Chr(9) & Chr(9) & TEST_LIST_UNIT(i), False
'                    Else
'                        Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i) & Chr(9) & Chr(9) & TEST_LIST_UNIT(i), False
'                    End If
                    Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i), False
                Next i
                Post test_list_log.output_box, vbCrLf, False
                test_list_log.output_box.SetFocus
                test_list_log.output_box.SelStart = 0
            End If
            'test_list_log.Show
        End If
        
'************************** STDF ***************************************************************
        If references.stdf_option.value = True Then
            Call Parse_STDF
            If IsVarArrayEmpty(TEST_LIST) = False Then
                test_list_log.output_box.value = "" 'clear the contents first
                'Post test_list_log.output_box, vbCrLf & "TNUM" & Chr(9) & "TEST NAME" & Chr(9) & Chr(9) & "TEST UNIT" & vbCrLf, False
                For i = 0 To UBound(TEST_LIST)
'                    If Len(TEST_LIST(i)) <= 40 Then
'                        Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i) & Chr(9) & Chr(9) & TEST_LIST_UNIT(i), False
'                    ElseIf Len(TEST_LIST(i)) <= 25 Then
'                         Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i) & Chr(9) & Chr(9) & Chr(9) & TEST_LIST_UNIT(i), False
'                    Else
'                        Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i) & Chr(9) & TEST_LIST_UNIT(i), False
'                    End If
                    Post test_list_log.output_box, vbCrLf & TEST_LIST_TNUM(i) & Chr(9) & TEST_LIST(i), False
                Next i
                Post test_list_log.output_box, vbCrLf, False
                test_list_log.output_box.SetFocus
                test_list_log.output_box.SelStart = 0
            End If
            'test_list_log.Show
        End If
'*************************************************************************************************
        
        If references.dlog_file_option.value = True Then
            Call Parse_Dlog_File
            If IsVarArrayEmpty(TEST_LIST) = False Then
                test_list_log.output_box.value = "" 'clear the contents first
                For i = 0 To UBound(TEST_LIST)
                    Post test_list_log.output_box, vbCrLf & TEST_LIST(i), False
                Next i
                Post test_list_log.output_box, vbCrLf, False
                test_list_log.output_box.SetFocus
                test_list_log.output_box.SelStart = 0
            End If
            'test_list_log.Show
        End If
        
        
        If references.reference_sheet_option.value = True Then
            'references.Hide
            Call Read_From_Reference_Sheet
            If IsVarArrayEmpty(TEST_LIST) = False Then
                test_list_log.output_box.value = "" 'clear the contents first
                For i = 0 To UBound(TEST_LIST)
                    Post test_list_log.output_box, vbCrLf & TEST_LIST(i), False
                Next i
                Post test_list_log.output_box, vbCrLf, False
                test_list_log.output_box.SetFocus
                test_list_log.output_box.SelStart = 0
            End If
            'test_list_log.Show
        End If
        
        If IsVarArrayEmpty(TEST_LIST) = True Then
            test_list_log.output_box.value = ""
            Post test_list_log.output_box, vbCrLf & "No tests extracted from selected source. Please check if your path or file is correct. ", True
            test_list_log.ok_button.Enabled = False
        Else
            test_list_log.ok_button.Enabled = True
        End If
        test_list_log.Show
           
    End If
    
End Sub

Private Sub reference_sheet_option_Click()

    If references.reference_sheet_option.value = True Then
    
        references.dtool_limfile_path.Enabled = False
        references.dtool_limfile_path.BackStyle = fmBackStyleTransparent
        
        references.stdf_path.Enabled = False
        references.stdf_path.BackStyle = fmBackStyleTransparent
        
        references.ltx_dlog_path.Enabled = False
        references.ltx_dlog_path.BackStyle = fmBackStyleTransparent
        
        references.browse_dlog.Enabled = False
        references.browse_limfile.Enabled = False
        references.browse_stdf.Enabled = False
        references.patch_stdf.Enabled = False
        
    End If

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode = vbFormControlMenu Then

        Cancel = True
        MsgBox "Please use the Cancel button to close this form.", vbOKOnly

    End If

End Sub
