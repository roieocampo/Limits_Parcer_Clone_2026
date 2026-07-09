Attribute VB_Name = "test_list_log"
Attribute VB_Base = "0{0E1DC178-3302-4D22-9FE7-E3BB12BDEB13}{B48881C4-1F4A-429F-B59E-D08C9E798112}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub cancel_button_Click()

    test_list_log.Hide

End Sub

Private Sub ok_button_Click()

'    If references.dtool_limfile_option = True And references.dtool_limfile_path <> "" Then
'        If MsgBox("Is your test list in the 'Reference' sheet generated from an ADGT-Converted STDF file, e.g. testnames similar to " & Chr(34) & "123.45 TESTNAME [UNIT]" & Chr(34) & "?" & vbCrLf & vbCrLf & "Example: " & Chr(34) & "1.0 PIN 1, BOOST CONTINUITY [MV]" & Chr(34) & vbCrLf & vbCrLf & "If not, and your test names exactly match those in your test program, select NO.", vbYesNo + vbDefaultButton2, "Verify Test Name Format") = vbNo Then
'            GT_STDF = False
'        Else
'            GT_STDF = True
'        End If
'    End If
    
'    If references.stdf_option = True And references.stdf_path <> "" Then
'        If MsgBox("Is your test list in the 'Reference' sheet generated from an ADGT-Converted STDF file, e.g. testnames similar to " & Chr(34) & "123.45 TESTNAME [UNIT]" & Chr(34) & "?" & vbCrLf & vbCrLf & "Example: " & Chr(34) & "1.0 PIN 1, BOOST CONTINUITY [MV]" & Chr(34) & vbCrLf & vbCrLf & "If not, and your test names exactly match those in your test program, select NO.", vbYesNo + vbDefaultButton2, "Verify Test Name Format") = vbNo Then
'            GT_STDF = False
'        Else
'            GT_STDF = True
'        End If
'    End If
    
'    If references.reference_sheet_option.value = True Then
'        If MsgBox("Is your test list in the 'Reference' sheet generated from an ADGT-Converted STDF file, e.g. testnames similar to " & Chr(34) & "123.45 TESTNAME [UNIT]" & Chr(34) & "?" & vbCrLf & vbCrLf & "Example: " & Chr(34) & "1.0 PIN 1, BOOST CONTINUITY [MV]" & Chr(34) & vbCrLf & vbCrLf & "If not, and your test names exactly match those in your test program, select NO.", vbYesNo + vbDefaultButton2, "Verify Test Name Format") = vbNo Then
'            GT_STDF = False
'        Else
'            GT_STDF = True
'        End If
'    End If

    test_list_log.Hide
    references.Hide

End Sub
