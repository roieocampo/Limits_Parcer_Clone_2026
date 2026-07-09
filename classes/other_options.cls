Attribute VB_Name = "other_options"
Attribute VB_Base = "0{B8B85CCB-6E8B-4CC6-B0A1-8D0CAE7403DC}{A91A3F9F-CF0C-4DB3-AB6D-7EC2B653964D}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub clear_Click()

    other_options.selector_var1.value = ""
    other_options.selector_var2.value = ""
    other_options.selector_var3.value = ""
    
    other_options.selector_var1_val.value = ""
    other_options.selector_var2_val.value = ""
    other_options.selector_var3_val.value = ""

End Sub

Private Sub CommandButton1_Click()

    Dim msg As String

    msg = "If you want the parser to fill-in the test numbers with its sub-test numbers (TNUM.XX), check this option. " _
            & "The sub test numbers will be incremented by 0.01 every time a DLOG is found. So if there's a difference " _
            & "between the number of tests the tool has extracted vs. your expected number of tests, the test numbers " _
            & "may be displayed inaccurately."
    
    MsgBox msg, vbInformation, "Test Number Help"

End Sub

Private Sub CommandButton2_Click()

    msg1 = "The limit selector allows you to choose which limit set you want to extract, " _
            & "in case they are dependent on a variable value. Just key in the variable name " _
            & "on the " & Chr(34) & "Selector Variable" & Chr(34) & " field, and then the value that corresponds to your limit set." & vbCrLf & vbCrLf _
            & "Example:" & vbCrLf & vbCrLf _
            & "The following lines are from an LTX program with 4 sets of limits." & vbCrLf & vbCrLf
    msg2 = "125    L=1 \ REM  1=EWR, 2=EFR, 3=EQR, 4=EQT" & vbCrLf & vbCrLf _
            & "34590 IF L=1 THEN IF T>=0.22US AND T<=0.88US THEN GO TO 34620" & vbCrLf _
            & "34595 IF L=2 THEN IF T>=0.17US AND T<=0.9US THEN GO TO 34620" & vbCrLf _
            & "34600 IF L=3 THEN IF T>=0.12US AND T<=0.93US THEN GO TO 34620" & vbCrLf _
            & "34605 IF L=4 THEN IF T>=0.02US AND T<=0.98US THEN GO TO 34620" & vbCrLf _
            & "34620 DLOG T US 5.3 " & Chr(34) & "TPHL(SENSE) V-S=100MV TO GATE-DN W 10NF" & Chr(34) & vbCrLf & vbCrLf _
            & "By default, the parser will show all these limits while reiterating the DLOG name. " _
            & "If you need the limits from the 1st set, then use this option by keying " & Chr(34) & "L" & Chr(34) & " into the " & Chr(34) & "Selector Variable" & Chr(34) & " field " _
            & "and then " & Chr(34) & "1" & Chr(34) & " in the " & Chr(34) & "Value" & Chr(34) & " field."
     
     MsgBox msg1 & msg2, vbInformation, "Manual Limit Set Selector"

End Sub

Private Sub CommandButton3_Click()

    other_options.custom_line_filter1.value = ""
    other_options.custom_line_filter2.value = ""
    other_options.custom_line_filter3.value = ""

End Sub

Private Sub CommandButton4_Click()

    Dim msg1 As String, msg2 As String
    
    msg1 = "These options will enable the parser to substitute values of up to 2nd or 3rd level if the limit variables equate to another variable, until the numerical value is found. " _
            & "However it may erroneously re-use values of variables if the variable being looked/searched for is recycled." _
    
    MsgBox msg1, vbInformation, "Advanced Limit Variables Substitution Help"

End Sub

Private Sub CommandButton5_Click()

    Dim msg1 As String
    
    msg1 = "Option is still under development. May result to some tests and limits to be skipped when GO TO commands are found. Check this option if you want to simulate the program flow via GOTO commands."
    
    MsgBox msg1, vbInformation, "GO TO Line Skipping"

End Sub

Private Sub custom_filter_help_Click()

    Dim msg1 As String, msg2 As String
    
    msg1 = "The custom filters are used to bypass lines that contain the user-specified filter strings. " _
            & "You can use of up to 3 strings to filter-out program lines. This is useful when you encounter datalog/" _
            & "limit conditions that are dependent on a certain variable value." & vbCrLf & vbCrLf _
            & "Example:" & vbCrLf & vbCrLf _
            & "The following lines are from an LTX program that is used for two variants of a product." & vbCrLf & vbCrLf
    msg2 = "REM M9=0 is for LTC1234" & vbCrLf _
            & "REM M9=1 is for LTC5678" & vbCrLf & vbCrLf _
            & "32145    IF M9=0 THEN IF A<A5(44) OR A>B5(44) THEN FAIL" & vbCrLf _
            & "32150    IF M9=1 THEN IF A<A6(44) OR A>B6(44) THEN FAIL" & vbCrLf _
            & "32155    DLOG A UA 5.1 " & Chr(34) & "I_OUT1(EN) @12V" & Chr(34) & vbCrLf & vbCrLf _
            & "By default, the parser will show all these limits while reiterating the DLOG name. " _
            & "If you need the limits for the 1st variant only, then use the custom filters to bypass M9=1. " _
            & "For this try pasting " & Chr(34) & "IF M9=1 THEN" & Chr(34) & " on any of the three input boxes of the custom filters."
     
     MsgBox msg1 & msg2, vbInformation, "Custom Line Filtering Help"

End Sub


Private Sub other_options_ok_Click()
       
    other_options.Hide
    Call validate_options

End Sub

Private Sub SEL_VAR_AUTO_Click()

    If other_options.sel_var_auto.value = True Then
        other_options.selector_var1.Enabled = False
        other_options.selector_var1.BackStyle = fmBackStyleTransparent
        other_options.selector_var1_val.Enabled = False
        other_options.selector_var1_val.BackStyle = fmBackStyleTransparent
        
        other_options.selector_var2.Enabled = False
        other_options.selector_var2.BackStyle = fmBackStyleTransparent
        other_options.selector_var2_val.Enabled = False
        other_options.selector_var2_val.BackStyle = fmBackStyleTransparent
        
        other_options.selector_var3.Enabled = False
        other_options.selector_var3.BackStyle = fmBackStyleTransparent
        other_options.selector_var3_val.Enabled = False
        other_options.selector_var3_val.BackStyle = fmBackStyleTransparent
    Else
        other_options.selector_var1.Enabled = True
        other_options.selector_var1.BackStyle = fmBackStyleOpaque
        other_options.selector_var1_val.Enabled = True
        other_options.selector_var1_val.BackStyle = fmBackStyleOpaque
        
        other_options.selector_var2.Enabled = True
        other_options.selector_var2.BackStyle = fmBackStyleOpaque
        other_options.selector_var2_val.Enabled = True
        other_options.selector_var2_val.BackStyle = fmBackStyleOpaque
        
        other_options.selector_var3.Enabled = True
        other_options.selector_var3.BackStyle = fmBackStyleOpaque
        other_options.selector_var3_val.Enabled = True
        other_options.selector_var3_val.BackStyle = fmBackStyleOpaque
    End If
    
End Sub
