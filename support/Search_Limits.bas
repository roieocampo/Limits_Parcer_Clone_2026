Attribute VB_Name = "Search_Limits"
Option Explicit

'function to search back previous lines when no limits found for the current DLOG line
'currently assumed that there is only one dlog line inside valid str array
Public Function Search_For_Lim_Lines(ByVal strline As String, ByVal current_line As Long, ByVal line_array As Variant)

    Dim string_arr As Variant, tnum As String, var2dlog As String, lim_flag As String, l As String, last_L As String
    Dim d As Integer, i As Integer, line_counter As Integer, k As Integer, v As Integer, ki As Integer, li As Integer, su As Integer
    Dim mode_keys As Variant, key As Variant, IS_MODE As Boolean, goto_flag As Integer, fail_flag As Boolean, si As Integer, tu As Integer
    Dim LIM_LINE_ARR1() As Variant, search_line As String, s As Integer, j As Integer, t As Integer, r As Integer, ti As Integer
    Dim limit_line As String, h As Integer, y As String, z As String, o As String, p As String, g As Integer
    Dim q As Integer, goto_line_num As String, u As Long ', sub_found As Boolean
    Dim lim_line_number As String, mi As Integer, marked As String, dlog_linenum As String
    
    NEGATED_LIMITS = False '1.1.3.4
    
    VAR2DLOG_COMMENT = ""
    SUB_LINES_INDEX = 0 'init
    var2dlog = ""
    limit_line = ""
    line_counter = 0
    k = 0
    d = 0
    q = 0
    
    '1.1.0.9
    IN_BETWEEN_LINES = False
    
    'Call Mode_Filter(strline, strline) ' removes unwanted MODES
    'split line into VALID strings' remove comment line
    'Call Custom_Line_Filter(strline, strline) '1.0.1.0 - remove lines with the specified filter string (other options)
    
    '1.1.2.7
    Call Reduce_Spaces(strline, strline)
    
    REM_Check (strline)
    
    'remove MODE<, MODE> and MODE<> from lines so that it will not be detected as limits
    'Call Remove_Extra_Mode_Conditions(VALID_STR(j), VALID_STR(j))
    
    DLOG_LINE = "" 'Clear contents to avoid logging blanks - 2/20/19
    For i = 0 To UBound(VALID_STR) ' added Chr(34) to check if the line is a valid DLOG line
        Call Mode_Filter(VALID_STR(i), VALID_STR(i)) ' removes unwanted MODES
        d = InStr(1, VALID_STR(i), "DLOG ")
        If d > 0 And d < Len(VALID_STR(i)) Then 'And InStr(1, VALID_STR(i), Chr(34)) > 0 Then
            DLOG_LINE = Trim(VALID_STR(i))
            DLOG_LINE_COMM = DLOG_LINE
            k = k + 1
        End If
    Next i
       
    For i = 0 To UBound(VALID_STR)
        j = InStr(1, VALID_STR(i), "THEN FAIL") '+ InStr(1, VALID_STR(i), "THEN  FAIL") - removed on 1.1.2.7
        If j > 0 And j < Len(VALID_STR(i)) Then
            limit_line = Trim(VALID_STR(i))
        End If
        If k > 0 Then
            CURR_LINE_DLOG = True
        Else
            CURR_LINE_DLOG = False
        End If
    Next i
            
    If DLOG_LINE <> "" Then
        'get the line number
        string_arr = Split(strline)
        If strline <> "" Then
            tnum = string_arr(0) ' 1st index
        End If
        
        d = 0
        string_arr = Split(Trim(DLOG_LINE))
        dlog_linenum = string_arr(0) '1.1.4.0
        For i = 0 To UBound(string_arr)
            If string_arr(i) <> "" Then
                If Trim(string_arr(i)) = "DLOG" Then
                    'start count
                    d = 1
                End If
                If d > 0 Then d = d + 1
                If d = 3 Then
                    var2dlog = string_arr(i) 'index of DLOG_LINE
                End If
                If d = 4 Then
                    UNIT2DLOG = string_arr(i)
                    Exit For
                End If
            End If
        Next i
        
        'blanks the unit if there are no specified unit in the DLOG line, i.e. returns 5.2
        If Strip(UNIT2DLOG, False) = "" Then UNIT2DLOG = ""
        
        '1.0.7.6
        '                   1.1A                        12A                         12UA                     12.3A                       12.3UA
        If var2dlog Like "#.#[A-Z]" Or var2dlog Like "##[A-Z]" Or var2dlog Like "##[A-Z][A-Z]" Or var2dlog Like "##.#[A-Z]" Or var2dlog Like "##.#[A-Z][A-Z]" _
            Or var2dlog Like "##.##[A-Z]" Or var2dlog Like "##.##[A-Z][A-Z]" Then
            '                   12.34A                      12.34UA
            
            d = 0
            string_arr = Split(Trim(DLOG_LINE))
            For i = 0 To UBound(string_arr)
                If string_arr(i) <> "" Then
                    If Trim(string_arr(i)) = "DLOG" Then
                        'start count
                        d = 1
                    End If
                    If d > 0 Then d = d + 1
                    If d = 4 Then
                        var2dlog = string_arr(i) 'index of DLOG_LINE
                    End If
                    If d = 5 Then
                    UNIT2DLOG = string_arr(i)
                        Exit For
                    End If
                End If
            Next i
            
        End If
        
        'd = InStr(1, limit_line, var2dlog)
        d = InStr(1, LIM_LINE, var2dlog & ")") + InStr(1, LIM_LINE, var2dlog & ">") + InStr(1, LIM_LINE, var2dlog & ")") _
            + InStr(1, LIM_LINE, var2dlog & "+") + InStr(1, LIM_LINE, var2dlog & "-") + InStr(1, LIM_LINE, var2dlog & "/") _
            + InStr(1, LIM_LINE, var2dlog & "*") + InStr(1, LIM_LINE, var2dlog & "<") + InStr(1, LIM_LINE, var2dlog & " )")
            
        If d > 0 And d < Len(DLOG_LINE) Then
            LIM_LINE = limit_line
        End If
        
        'if limit was found on the same line as the dlog string and dlog is later than limit
        t = InStr(1, strline, limit_line)
        s = InStr(1, strline, DLOG_LINE)
        If limit_line <> "" And t < s Then
            LIM_LINE = limit_line
        Else
            LIM_LINE = ""
        End If
        
        DLOG_LINE = Trim(Getstring(DLOG_LINE, """"))
        
        'If LIM_LINE = "" Then
        If LIM_LINE = "" And var2dlog <> "" Then '1.0.7.6
            
            If VAR2DLOG_MODDED = True Then var2dlog = VAR2DLOG_ARRAY '1.0.8.6
        
            For i = current_line - 1 To LBound(line_array) Step -1
            
                If Cancel_Exec = True Then
                    tbox_output = vbCrLf & vbCrLf & "==============================" _
                                         & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                         & vbCrLf & "==============================" & vbCrLf
                    If CANCELED_Displayed = False Then
                        Post parser_main.output_log, vbCrLf & tbox_output, False
                        CANCELED_Displayed = True
                    End If
                    DoEvents
                    Exit Function
                End If
            
                search_line = Trim(line_array(i))

                If search_line <> "" Then Call Reduce_Spaces(search_line, search_line)
                
                lim_line_number = Trim(Get_LineNum(search_line))
                
                'Skip line when linenum is marked/filtered line number - 1.1.4.0
                If LINE_SKIP = True Then
                    marked = lim_line_number
                    If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
                        For mi = 0 To UBound(FILTERED_TNUMS)
                            If marked <> "" Then
                                If FILTERED_TNUMS(mi) = marked Then
                                    'Skip
                                    GoTo NEXT_LINE
                                End If
                            End If
                        Next mi
                    End If
                End If
                
                If strline <> "" Then REM_Check (search_line)
                               
                'q = InStr(1, search_line, "TEST #")
                q = 0
                
                For k = 0 To UBound(VALID_STR)
                
                    '1.1.0.9
                    IN_BETWEEN_LINES = False
                
                    Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES - 1.0.7.0
                    
                    If VALID_STR(k) <> "" Then
                        
                        If LIM_INDEX > 0 Then   '1.1.4.4
                        Call Reduce_Spaces(VALID_STR(k), VALID_STR(k))
                            If VALID_STR(k) = lim_line_number & " TEST" Then
                                q = q + 1
                            End If
                        End If
                    
                        '1.1.2.7
                        q = q + InStr(1, VALID_STR(k), "TEST #") 'added loop termination
                        q = q + InStr(1, VALID_STR(k), "MEASURE MM INTO " & var2dlog) '1.1.2.7
                        q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW INTO " & var2dlog) '1.1.2.7
                        q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW AVERAGE INTO " & var2dlog) '1.1.2.7
                        q = q + InStr(1, VALID_STR(k), "MEASURE COUNTER INTO " & var2dlog) '1.1.2.7
                        If InStr(1, line_array(i - 1), " GO TO ") <> 0 And CONDITIONAL_DLOG = False _
                            And InStr(1, VALID_STR(k), "DLOG " & var2dlog) <> 0 Then CONDITIONAL_DLOG = True
                        If CONDITIONAL_DLOG = False Then q = q + InStr(1, VALID_STR(k), "DLOG " & var2dlog & " ") '1.1.2.7
                        'terminate as well if var2dlog came from an equation + 1.1.5.8: skip q+1 if line is dlog line
                        If InStr(1, VALID_STR(k), var2dlog & "=") > 0 And InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 _
                           And InStr(1, VALID_STR(k), "DLOG ") = 0 And InStr(1, VALID_STR(k), Chr(34)) = 0 Then q = q + 1
                        
                        '1.1.2.7
                        'no need to process the line if the line does not contain "<" or ">".
                        If InStr(1, search_line, ">") = 0 And InStr(1, search_line, "<") = 0 Then
                            GoTo NEXT_LINE
                        End If
                    
                        '1.0.4.5
                        If k > 0 Then 'attach the line number to valid string
                            VALID_STR(k) = lim_line_number & "  " & VALID_STR(k)
                        End If
                        
                        MODE_FLAG = False ' init
                        '============== search strings for conditional lines ====================
                        'Check if the line contains MODE = 1,2,3 etc
                        mode_keys = Array("MODE1", "MODE2", "MODE3", "MODE4")
                        For Each key In mode_keys
                        s = InStr(1, VALID_STR(k), key)
                            If s > 0 And Len(key) < Len(VALID_STR(k)) Then
                                IS_MODE = True
                            Else
                                IS_MODE = False
                            End If
                            MODE_FLAG = MODE_FLAG Or IS_MODE
                        Next key
             
                        'Look for FAIL key only
                        key = "FAIL"
                        s = InStr(1, line_array(current_line - 1), key)
                        If s > 0 And InStr(1, line_array(current_line - 1), " THEN ") = 0 And InStr(1, line_array(current_line - 1), " IF ") = 0 Then
                            'str_len = s + Len(key) - 1 'line length if FAIL has no succeeding texts
                            fail_flag = True
                        Else
                            fail_flag = False
                        End If
                        
                        'This is erroneosly chosen as the limit line for "A"
                        '22786    IF A<(A6(53)+2.9V )-5MV OR A>(A6(53)+2.9V )+5MV THEN FAIL
                        '22788    DLOG A6(53) 4.3 "CAL:VGS2 PBAD LO VTH,SOURCE2=2.9V"
                        
                        goto_flag = InStr(1, VALID_STR(k), " GO TO ") '+ InStr(1, VALID_STR(k), " GO  TO ") - removed since reduce_spaces is already added (1.1.2.7)
                        d = InStr(1, VALID_STR(k), "DLOG ") '1.1.2.7 - removed the space leading DLOG
                        v = InStr(1, VALID_STR(k), " " & var2dlog & ">") + InStr(1, VALID_STR(k), " " & var2dlog & "<") _
                            + InStr(1, VALID_STR(k), " " & var2dlog & " <") + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ">") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " <") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " >") _
                            + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<") + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">") _
                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & " <") + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & " >") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & " <") + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & " >") _
                            + InStr(1, VALID_STR(k), "ABS" & var2dlog & ">") + InStr(1, VALID_STR(k), "ABS" & var2dlog & "<") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & "-") + InStr(1, VALID_STR(k), "(" & var2dlog & "+") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & "/") + InStr(1, VALID_STR(k), "(" & var2dlog & "*") _
'                            + InStr(1, VALID_STR(k), "-" & var2dlog & ")") + InStr(1, VALID_STR(k), "+" & var2dlog & ")") _
'                            + InStr(1, VALID_STR(k), "/" & var2dlog & ")") + InStr(1, VALID_STR(k), "*" & var2dlog & ")") _
'                            + InStr(1, VALID_STR(k), var2dlog & " )") + InStr(1, VALID_STR(k), var2dlog & " ))")

'                        'Detect two occurrences of 'THEN' and remove 1st THEN backwards - ver 0.9.9.7
'                        ki = 0 '1st instance
'                        li = 0 '2nd instance
'                        ki = InStr(1, VALID_STR(k), " THEN ")
'                        If ki > 0 Then
'                            li = InStr(ki + 5, VALID_STR(k), " THEN")
'                        End If
'                        If li <> 0 And li > ki And ki <> 0 And v <> 0 And v > ki Then
'                            VALID_STR(k) = Mid(VALID_STR(k), ki + 5, Len(VALID_STR(k)))
'                        End If
                       
                        'Add other variable selectors 1.0.1.5
'                        If SEL_VAR_AUTO_DET = True Then
'                            For li = 0 To UBound(VAR_S)
'                                If (InStr(1, VALID_STR(k), VAR_S(li) & "=") > 0 Or InStr(1, VALID_STR(k), VAR_S(li) & " =") > 0 _
'                                    Or InStr(1, VALID_STR(k), VAR_S(li) & ">") > 0 Or InStr(1, VALID_STR(k), VAR_S(li) & "<") > 0) And VAR_S(li) <> "" Then
'                                    su = InStr(1, VALID_STR(k), " IF ")
'                                    tu = InStr(1, VALID_STR(k), " THEN ")
'                                    ti = InStr(1, VALID_STR(k), " " & var2dlog & ">") _
'                                        + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & ">") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " >") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & ">") _
'                                        + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
'                                        + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">") _
'                                        + InStr(1, VALID_STR(k), "ABS" & var2dlog & ">") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
'                                    si = InStr(1, VALID_STR(k), " " & var2dlog & "<") _
'                                        + InStr(1, VALID_STR(k), " " & var2dlog & " <") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & "<") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " <") _
'                                        + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & "<") _
'                                        + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") _
'                                        + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<") _
'                                        + InStr(1, VALID_STR(k), "ABS" & var2dlog & "<") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
'                                    If su < tu And (tu < ti Or tu < si) And su <> 0 Then
'                                        MODE_FLAG = True
'                                        Exit For
'                                    End If
'                                End If
'                            Next li
'                        Else
                            su = InStr(1, VALID_STR(k), " IF ")
                            tu = InStr(1, VALID_STR(k), " THEN ")
                            ti = InStr(1, VALID_STR(k), " " & var2dlog & ">") _
                                + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & ">") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " >") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & ">") _
                                + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
                                + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">") _
                                + InStr(1, VALID_STR(k), "ABS" & var2dlog & ">") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
                            si = InStr(1, VALID_STR(k), " " & var2dlog & "<") _
                                + InStr(1, VALID_STR(k), " " & var2dlog & " <") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & "<") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " <") _
                                + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & "<") _
                                + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") _
                                + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<") _
                                + InStr(1, VALID_STR(k), "ABS" & var2dlog & "<") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
                            If su < tu And (tu < ti Or tu < si) And su <> 0 Then
                                MODE_FLAG = True
                                '1.1.0.9
                                LIM_LINENUM = Get_LineNum(VALID_STR(k))
                                Call Get_GOTO_LineNum(VALID_STR(k), GOTO_LINENUM)
                            End If
'                        End If
                        
                        '1.1.2.7 - move out lim_linenum extraction
                        If LIM_LINENUM = "" Then LIM_LINENUM = Get_LineNum(VALID_STR(k))
                        If GOTO_LINENUM = "" Then Call Get_GOTO_LineNum(VALID_STR(k), GOTO_LINENUM)
                        
                        '1.1.0.9
                        If IsNumeric(dlog_linenum) And IsNumeric(LIM_LINENUM) And IsNumeric(GOTO_LINENUM) Then
                            If CLng(dlog_linenum) > CLng(GOTO_LINENUM) And CLng(GOTO_LINENUM) > CLng(LIM_LINENUM) Then
                                IN_BETWEEN_LINES = True
                            End If
                        Else
                            IN_BETWEEN_LINES = False
                        End If
                                                          
                        'lim_flag = InStr(1, VALID_STR(k), " THEN FAIL") + InStr(1, VALID_STR(k), " THEN  FAIL") + InStr(1, VALID_STR(k), " THEN DISQ BINS")
                        lim_flag = InStr(1, VALID_STR(k), " THEN FAIL") + InStr(1, VALID_STR(k), " THEN DISQ BINS") '1.1.2.7
                        If d = 0 And v > 0 And MODE_FLAG = False And lim_flag > 0 Then
                            PREV_LINE_LIMS = True
                            LIM_LINE = VALID_STR(k)
                            LIM_INDEX = 0
                            'Exit For
                            GoTo EXIT_LOOP
                        '1.0.1.4 updated conditions below, to check previous line prior DLOG_LINE, some TE point their GO TO to a REM line prior DLOG
                        ElseIf d = 0 And v > 0 And MODE_FLAG = False And goto_flag > 0 Then
                            If InStr(1, VALID_STR(k), Trim(Get_LineNum(DLOG_LINE_COMM))) > 0 Or _
                            (InStr(1, VALID_STR(k), Trim(Get_LineNum(line_array(current_line - 1)))) > 0 _
                            And current_line > 1 And InStr(1, line_array(current_line - 1), " REM") > 0 _
                            And (InStr(1, line_array(current_line - 1), " FAIL") = 0 And InStr(1, line_array(current_line - 1), " GO TO") = 0)) Or IN_BETWEEN_LINES = True Then
                                PREV_LINE_LIMS = True
                                LIM_LINE = VALID_STR(k)
                                LIM_INDEX = 0
                                'Exit For
                                GoTo EXIT_LOOP
                            End If
                        ElseIf MODE_FLAG = True And v > 0 And lim_flag > 0 Then 'IF MODEX=X THEN LIMITS THEN FAIL
                            ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
                            LIM_LINE_ARR1(LIM_INDEX) = VALID_STR(k)
                            LIM_INDEX = LIM_INDEX + 1
                            GoTo NEXT_LINE ' lim line already found, dont care about succeeding \
                        'ElseIf s > 0 And MODE_FLAG = True And v > 0 And goto_flag > 0 And fail_flag = True Then 'IF MODEX=X THEN LIMITS THEN GO TO
                        ElseIf MODE_FLAG = True And v > 0 And goto_flag > 0 Then 'IF MODEX=X THEN LIMITS THEN GO TO
                            If InStr(1, VALID_STR(k), Trim(Get_LineNum(DLOG_LINE_COMM))) > 0 Or IN_BETWEEN_LINES = True Or _
                                (InStr(1, VALID_STR(k), Trim(Get_LineNum(line_array(current_line - 1)))) > 0 _
                                And current_line > 1 And InStr(1, line_array(current_line - 1), " REM") > 0 _
                                And InStr(1, line_array(current_line - 1), " FAIL") = 0 And (InStr(1, line_array(current_line - 1), " GO TO") = 0 _
                                Or InStr(1, line_array(current_line - 1), " THEN GO TO ") > 0)) Then
                                ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
                                LIM_LINE_ARR1(LIM_INDEX) = VALID_STR(k)
                                LIM_INDEX = LIM_INDEX + 1
                                GoTo NEXT_LINE
                            End If
                        End If
                        If LIM_INDEX > 0 And v = 0 Then
                            GoTo EXIT_LOOP
                        End If
                        
                    End If

                Next k
NEXT_LINE:
                'exit when 30 lines were already scanned upwards or "TEST #" string is found
                line_counter = line_counter + 1
                If line_counter > 200 Or q > 0 Then Exit For
            Next i
EXIT_LOOP: 'already found
        LIM_LINE_COMM = LIM_LINE
        End If 'if LIM_LINE is blank
    End If
        

'remove var2dlog of any operators
'Can't find "DLOG 0.4V /Z2 OHMS 5.1 "-200MV LINK CONTINUITY (10K)"
'var is in the 3rd segment
'var2dlog = Replace(var2dlog, "/", "")
'var2dlog = Replace(var2dlog, "-", "")

'IF LIM LINE IS STILL BLANK USE THE 3RD SEGMENT
'If 0 Then
'    If LIM_LINE = "" And LIM_INDEX = 0 Then
'
'        var2dlog = ""
'        limit_line = ""
'        line_counter = 0
'        k = 0
'        d = 0
'
'        'split line into VALID strings' remove comment line
'        REM_Check (strline)
'
'        For i = 0 To UBound(VALID_STR)
'            Call Mode_Filter(VALID_STR(i), VALID_STR(i)) ' removes unwanted MODES '1.0.6.7
'            d = InStr(1, VALID_STR(i), "DLOG ")
'            If d > 0 And d < Len(VALID_STR(i)) Then
'                DLOG_LINE = Trim(VALID_STR(i))
'                DLOG_LINE_COMM = DLOG_LINE
'                k = k + 1
'            End If
'        Next i
'
'        For i = 0 To UBound(VALID_STR)
'            j = InStr(1, VALID_STR(i), "THEN FAIL") + InStr(1, VALID_STR(i), "THEN  FAIL")
'            If j > 0 And j < Len(VALID_STR(i)) Then
'                limit_line = Trim(VALID_STR(i))
'            End If
'            If k > 0 Then
'                CURR_LINE_DLOG = True
'            Else
'                CURR_LINE_DLOG = False
'            End If
'        Next i
'
'        d = 0
'        string_arr = Split(Trim(DLOG_LINE))
'        For i = 0 To UBound(string_arr)
'            If string_arr(i) <> "" Then
'                If Trim(string_arr(i)) = "DLOG" Then
'                    'start count
'                    d = 1
'                End If
'                If d > 0 Then d = d + 1
'                If d = 3 Then
'                    var2dlog = string_arr(i) 'index of DLOG_LINE
'                End If
'                If d = 4 Then
'                    UNIT2DLOG = string_arr(i)
'                    Exit For
'                End If
'            End If
'        Next i
'
'        'blanks the unit if there are no specified unit in the DLOG line, i.e. returns 5.2
'        If Strip(UNIT2DLOG, False) = "" Then UNIT2DLOG = ""
'
'        If var2dlog Like "#.#[A-Z]" Or var2dlog Like "##[A-Z]" Or var2dlog Like "##.#[A-Z]" Or var2dlog Like "##.#[A-Z][A-Z]" _
'            Or var2dlog Like "##.##[A-Z]" Or var2dlog Like "##.##[A-Z][A-Z]" Then
'
'            d = 0
'            string_arr = Split(Trim(DLOG_LINE))
'            For i = 0 To UBound(string_arr)
'                If string_arr(i) <> "" Then
'                    If Trim(string_arr(i)) = "DLOG" Then
'                        'start count
'                        d = 1
'                    End If
'                    If d > 0 Then d = d + 1
'                    If d = 4 Then
'                        var2dlog = string_arr(i) 'index of DLOG_LINE
'                    End If
'                    If d = 5 Then
'                    UNIT2DLOG = string_arr(i)
'                        Exit For
'                    End If
'                End If
'            Next i
'
'        End If
'
''        var2dlog = Replace(var2dlog, "/", "")
''        var2dlog = Replace(var2dlog, "*", "")
''        var2dlog = Replace(var2dlog, "+", "")
'
'        d = InStr(1, limit_line, var2dlog)
'        If d > 0 And d < Len(DLOG_LINE) Then
'            LIM_LINE = limit_line
'        End If
'
'        'if limit was found on the same line as the dlog string and dlog is later than limit
'        t = InStr(1, strline, limit_line)
'        s = InStr(1, strline, DLOG_LINE)
'        If limit_line <> "" And t < s Then
'            LIM_LINE = limit_line
'        Else
'            LIM_LINE = ""
'        End If
'
'        DLOG_LINE_COMM = DLOG_LINE
'        DLOG_LINE = Getstring(DLOG_LINE, """")
'
'        '                   A                             C12                      A(1)                           B(23)                    B(123)                       B1(123)                            B12(123)
'        If var2dlog Like "[A-Z]" Or var2dlog Like "[A-Z][0-9]" Or var2dlog Like "[A-Z]##" Or var2dlog Like "[A-Z](#)" Or var2dlog Like "[A-Z](##)" Or var2dlog Like "[A-Z](###)" Or var2dlog Like "[A-Z]#(###)" Or var2dlog Like "[A-Z]##(###)" Then
'
'            For i = current_line - 1 To LBound(line_array) Step -1
'                search_line = Trim(line_array(i))
'
'                'get valid strings only
'                'Call Mode_Filter(search_line, search_line) ' removes unwanted MODES
'
'                REM_Check (search_line)
'
'                q = 0
'
'                For k = 0 To UBound(VALID_STR)
'
'                    q = q + InStr(1, VALID_STR(k), " TEST #") + InStr(1, VALID_STR(k), " TEST  #")
'                    q = q + InStr(1, VALID_STR(k), " MEASURE MM INTO " & var2dlog) '1.1.0.3
'                    q = q + InStr(1, VALID_STR(k), " MEASURE COUNTER INTO " & var2dlog) '1.1.0.3
'
'                    Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES - 1.0.7.0
'
'                    If VALID_STR(k) <> "" Then
'
'                        MODE_FLAG = False ' init
'                        '============== search strings for conditional lines ====================
'                        'Check if the line contains MODE = 1,2,3 etc
'                        mode_keys = Array("MODE1", "MODE2", "MODE3", "MODE4")
'                        For Each key In mode_keys
'                        s = InStr(1, VALID_STR(k), key)
'                            If s > 0 And Len(key) < Len(VALID_STR(k)) Then
'                                IS_MODE = True
'                            Else
'                                IS_MODE = False
'                            End If
'                            MODE_FLAG = MODE_FLAG Or IS_MODE
'                        Next key
'
'                        'Look for FAIL key only
'                        key = "FAIL"
'                        s = InStr(1, line_array(current_line - 1), key)
'                        If s > 0 And InStr(1, line_array(current_line - 1), " THEN ") = 0 And InStr(1, line_array(current_line - 1), " IF ") = 0 Then
'                            'str_len = s + Len(key) - 1 'line length if FAIL has no succeeding texts
'                            fail_flag = True
'                        Else
'                            fail_flag = False
'                        End If
'
'                        goto_flag = InStr(1, VALID_STR(k), " GO TO ") + InStr(1, VALID_STR(k), " GO  TO ")
'                        d = InStr(1, VALID_STR(k), " DLOG ")
'                        v = InStr(1, VALID_STR(k), " " & var2dlog & ">") + InStr(1, VALID_STR(k), " " & var2dlog & "<") _
'                            + InStr(1, VALID_STR(k), " " & var2dlog & " <") + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ">") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " <") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " >") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<") + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & " <") + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & " >") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & " <") + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & " >") _
'                            + InStr(1, VALID_STR(k), "ABS" & var2dlog & ">") + InStr(1, VALID_STR(k), "ABS" & var2dlog & "<") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
''                            + InStr(1, VALID_STR(k), "(" & var2dlog & "-") + InStr(1, VALID_STR(k), "(" & var2dlog & "+") _
''                            + InStr(1, VALID_STR(k), "(" & var2dlog & "/") + InStr(1, VALID_STR(k), "(" & var2dlog & "*") _
''                            + InStr(1, VALID_STR(k), "-" & var2dlog & ")") + InStr(1, VALID_STR(k), "+" & var2dlog & ")") _
''                            + InStr(1, VALID_STR(k), "/" & var2dlog & ")") + InStr(1, VALID_STR(k), "*" & var2dlog & ")") _
''                            + InStr(1, VALID_STR(k), var2dlog & " )") + InStr(1, VALID_STR(k), var2dlog & " ))")
'
''                        'Detect two occurrences of 'THEN' and remove 1st THEN backwards - ver 0.9.9.7
''                        ki = 0 '1st instance
''                        li = 0 '2nd instance
''                        ki = InStr(1, VALID_STR(k), " THEN ")
''                        If ki > 0 Then
''                            li = InStr(ki + 5, VALID_STR(k), " THEN")
''                        End If
''                        If li <> 0 And li > ki And ki <> 0 And v <> 0 And v > ki Then
''                            VALID_STR(k) = Mid(VALID_STR(k), ki + 5, Len(VALID_STR(k)))
''                        End If
'
'                        'Add other variable selectors 1.0.1.5
'                        su = InStr(1, VALID_STR(k), " IF ")
'                        tu = InStr(1, VALID_STR(k), " THEN ")
'                        ti = InStr(1, VALID_STR(k), " " & var2dlog & ">") _
'                            + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & ">") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & ">") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">") _
'                            + InStr(1, VALID_STR(k), "ABS" & var2dlog & ">") '1.0.6.8
'                        si = InStr(1, VALID_STR(k), " " & var2dlog & "<") _
'                            + InStr(1, VALID_STR(k), " " & var2dlog & " <") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & "<") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") _
'                            + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & "<") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") _
'                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<") _
'                            + InStr(1, VALID_STR(k), "ABS" & var2dlog & "<") '1.0.6.8
'                        If su < tu And (t < ti Or tu < si) And su <> 0 Then
'                            MODE_FLAG = True
'                        End If
'
'                        lim_flag = InStr(1, VALID_STR(k), " THEN FAIL") + InStr(1, VALID_STR(k), " THEN  FAIL")
'                        If d = 0 And v > 0 And MODE_FLAG = False And lim_flag > 0 Then
'                            'PREV_LINE_LIMS = True
'                            LIM_LINE = VALID_STR(k)
'                            LIM_INDEX = 0
'                            'Exit For
'                            GoTo EXIT_LOOP2
'                        ElseIf s > 0 And MODE_FLAG = True And v > 0 And lim_flag > 0 Then 'IF MODEX=X THEN LIMITS THEN GO TO
'                            ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
'                            LIM_LINE_ARR1(LIM_INDEX) = VALID_STR(k)
'                            LIM_INDEX = LIM_INDEX + 1
'                            GoTo NEXT_LINE2: ' lim line already found, dont care about succeeding \
'                        ElseIf s > 0 And MODE_FLAG = True And v > 0 And goto_flag > 0 And fail_flag = True Then 'IF MODEX=X THEN LIMITS THEN FAIL
'                            ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
'                            LIM_LINE_ARR1(LIM_INDEX) = VALID_STR(k)
'                            LIM_INDEX = LIM_INDEX + 1
'                            GoTo NEXT_LINE2: ' lim line already found, dont care about succeeding \
'                        End If
'
'                        If LIM_INDEX > 0 And v = 0 Or (lim_flag = 0 Or goto_flag = 0) Then
'                            GoTo EXIT_LOOP2
'                        End If
'
'                    End If
'
'                Next k
'NEXT_LINE2:
'                line_counter = line_counter + 1
'                If line_counter > 30 Or q > 0 Then Exit For
'            Next i
'EXIT_LOOP2:
'
'        If LIM_LINE <> "" Then LIM_LINE_COMM = LIM_LINE
'        End If
'    End If 'if LIM_LINE is blank
'End If ' if 0
    SUB_FOUND = False
'LAST TRY on SEARCHING for LIMITS by going into SUBS
    If DLOG_LINE <> "" Then
    
        If LIM_LINE = "" And LIM_INDEX = 0 Then
        
            line_counter = 0
            
            SUB_LINES_INDEX = 0 'init
            'SUB_FOUND = False
        
            For i = current_line - 1 To LBound(line_array) Step -1
            
                If Cancel_Exec = True Then
                    tbox_output = vbCrLf & vbCrLf & "==============================" _
                                         & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                         & vbCrLf & "==============================" & vbCrLf
                    If CANCELED_Displayed = False Then
                        Post parser_main.output_log, vbCrLf & tbox_output, False
                        CANCELED_Displayed = True
                    End If
                    DoEvents
                    Exit Function
                End If
            
                search_line = Trim(line_array(i))
                
                If search_line <> "" Then Call Reduce_Spaces(search_line, search_line)
                
                'Skip line when linenum is marked/filtered line number - 1.1.4.0
'                If LINE_SKIP = True Then
'                    marked = Trim(Get_LineNum(search_line))
'                    If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
'                        For mi = 0 To UBound(FILTERED_TNUMS)
'                            If marked <> "" Then
'                                If FILTERED_TNUMS(mi) = marked Then
'                                    'Skip
'                                    GoTo NEXT_LINE3
'                                End If
'                            End If
'                        Next mi
'                    End If
'                End If
                
                'get valid strings only
                If strline <> "" Then REM_Check (search_line)
                
                'q = InStr(1, search_line, "TEST #")
                q = 0
                
                For k = 0 To UBound(VALID_STR)
                
                    Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES - 1.0.7.0
                    
                    '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "TEST #") 'added loop termination
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW AVERAGE INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE COUNTER INTO " & var2dlog) '1.1.2.7
                    'If CONDITIONAL_DLOG = False Then q = q + InStr(1, VALID_STR(k), " DLOG " & var2dlog & " ") '1.1.2.7
                    'terminate as well if var2dlog came from an equation + 1.1.5.8: skip q+1 if line is dlog line
                    If InStr(1, VALID_STR(k), var2dlog & "=") > 0 And InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 _
                       And InStr(1, VALID_STR(k), "DLOG ") = 0 And InStr(1, VALID_STR(k), Chr(34)) = 0 Then q = q + 1
                    
                    '1.1.2.7
                    'no need to process the line if the line does not contain "<" or ">".
                    If InStr(1, search_line, ">") = 0 And InStr(1, search_line, "<") = 0 And InStr(1, search_line, " GO ") = 0 And InStr(1, search_line, " SUB ") = 0 Then
                        GoTo NEXT_LINE3
                    End If
                
                    If VALID_STR(k) <> "" Then
                    
                        MODE_FLAG = False ' init
                        
                        If InStr(1, VALID_STR(k), " GO SUB ") > 0 Then '1.1.4.1 - added this as the go to line is mistaken sa sub.
                            Call get_goto_line(VALID_STR(k), goto_line_num)
                        Else
                            goto_line_num = ""
                        End If
                        'SUB_LINES_INDEX = 0 'init
                        'SUB_FOUND = False
                        
                        If goto_line_num <> "" Then
                            Call goto_sub(goto_line_num, line_array, i)
                        End If
                        
                        If SUB_LINES_INDEX <> 0 Then
                        
                              For u = 0 To UBound(SUB_LINES)
                              
                                '1.1.2.7 - no need to process the line if the line does not contain "<" or ">".
                                If InStr(1, SUB_LINES(u), ">") = 0 And InStr(1, SUB_LINES(u), "<") = 0 Then
                                    SUB_LINES(u) = ""
                                    GoTo NEXT_LINE3
                                End If
                                If SUB_LINES(u) <> "" Then
                                    Call Reduce_Spaces(SUB_LINES(u), strline)
                                    SUB_LINES(u) = strline 'due to byref error
                                End If
                            
                                'get valid strings only
                                Call Mode_Filter(SUB_LINES(u), strline) ' removes unwanted MODES
                                SUB_LINES(u) = strline
                                
                                '============== search strings for conditional lines ====================
                                'Check if the line contains MODE = 1,2,3 etc
                                mode_keys = Array("MODE1", "MODE2", "MODE3", "MODE4")
                                For Each key In mode_keys
                                s = InStr(1, SUB_LINES(u), key)
                                    If s > 0 And Len(key) < Len(SUB_LINES(u)) Then
                                        IS_MODE = True
                                    Else
                                        IS_MODE = False
                                    End If
                                    MODE_FLAG = MODE_FLAG Or IS_MODE
                                Next key
                                                                
                                'Look for FAIL key only
                                key = "FAIL"
                                s = InStr(1, line_array(current_line - 1), key)
                                If s > 0 And InStr(1, line_array(current_line - 1), " THEN ") = 0 And InStr(1, line_array(current_line - 1), " IF ") = 0 Then
                                    'str_len = s + Len(key) - 1 'line length if FAIL has no succeeding texts
                                    fail_flag = True
                                Else
                                    fail_flag = False
                                End If
                                
                                goto_flag = InStr(1, SUB_LINES(u), " GO TO ") '+ InStr(1, VALID_STR(k), " GO  TO ")
                                d = InStr(1, SUB_LINES(u), "DLOG ") '1.1.2.7 - removed the space leading DLOG
                                v = InStr(1, SUB_LINES(u), " " & var2dlog & ">") + InStr(1, SUB_LINES(u), " " & var2dlog & "<") _
                                    + InStr(1, SUB_LINES(u), " " & var2dlog & " <") + InStr(1, SUB_LINES(u), " " & var2dlog & " >") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & "<") + InStr(1, SUB_LINES(u), "(" & var2dlog & ">") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & "<") + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & ">") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & " <") + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & " >") _
                                    + InStr(1, SUB_LINES(u), "( " & var2dlog & ")" & "<") + InStr(1, SUB_LINES(u), "( " & var2dlog & ")" & ">") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & " )" & "<") + InStr(1, SUB_LINES(u), "(" & var2dlog & " )" & ">") _
                                    + InStr(1, SUB_LINES(u), "( " & var2dlog & " )" & "<") + InStr(1, SUB_LINES(u), "( " & var2dlog & " )" & ">") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & " )" & " <") + InStr(1, SUB_LINES(u), "(" & var2dlog & " )" & " >") _
                                    + InStr(1, SUB_LINES(u), "X(L)") + InStr(1, SUB_LINES(u), "Y(L)") _
                                    + InStr(1, SUB_LINES(u), "ABS" & var2dlog & ">") + InStr(1, SUB_LINES(u), "ABS" & var2dlog & "<") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8
'                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & "-") + InStr(1, SUB_LINES(u), "(" & var2dlog & "+") _
'                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & "/") + InStr(1, SUB_LINES(u), "(" & var2dlog & "*") _
'                                    + InStr(1, SUB_LINES(u), "-" & var2dlog & ")") + InStr(1, SUB_LINES(u), "+" & var2dlog & ")") _
'                                    + InStr(1, SUB_LINES(u), "/" & var2dlog & ")") + InStr(1, SUB_LINES(u), "*" & var2dlog & ")") _
'                                    + InStr(1, SUB_LINES(u), var2dlog & " )") + InStr(1, SUB_LINES(u), var2dlog & " ))")
                        
                                'Detect two occurrences of 'THEN' and remove 1st THEN backwards - ver 0.9.9.7
'                                ki = 0 '1st instance
'                                li = 0 '2nd instance
'                                ki = InStr(1, SUB_LINES(u), " THEN ")
'                                If ki > 0 Then
'                                    li = InStr(ki + 5, SUB_LINES(u), " THEN")
'                                End If
'                                If li <> 0 And li > ki And ki <> 0 And v <> 0 And v > ki Then
'                                    SUB_LINES(u) = Mid(SUB_LINES(u), ki + 5, Len(SUB_LINES(u)))
'                                End If

                                'Add other variable selectors 1.0.1.5
                                s = InStr(1, SUB_LINES(u), " IF ")
                                t = InStr(1, SUB_LINES(u), " THEN ")
                                ti = InStr(1, SUB_LINES(u), " " & var2dlog & ">") _
                                    + InStr(1, SUB_LINES(u), " " & var2dlog & " >") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ">") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & ">") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & " >") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & " )" & ">") _
                                    + InStr(1, SUB_LINES(u), "( " & var2dlog & ")" & ">") _
                                    + InStr(1, SUB_LINES(u), "( " & var2dlog & " )" & ">") _
                                    + InStr(1, SUB_LINES(u), "ABS" & var2dlog & ">") '1.0.6.8
                                si = InStr(1, SUB_LINES(u), " " & var2dlog & "<") _
                                    + InStr(1, SUB_LINES(u), " " & var2dlog & " <") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & "<") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & "<") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & ")" & " <") _
                                    + InStr(1, SUB_LINES(u), "(" & var2dlog & " )" & "<") _
                                    + InStr(1, SUB_LINES(u), "( " & var2dlog & ")" & "<") _
                                    + InStr(1, SUB_LINES(u), "( " & var2dlog & " )" & "<") _
                                    + InStr(1, SUB_LINES(u), "ABS" & var2dlog & "<") '1.0.6.8
                                If s < t And (t < ti Or t < si) Then
                                    MODE_FLAG = True
                                End If

                                lim_flag = InStr(1, SUB_LINES(u), " THEN FAIL") + InStr(1, SUB_LINES(u), " THEN  FAIL")
                                If d = 0 And v > 0 And MODE_FLAG = False And lim_flag > 0 Then
                                    PREV_LINE_LIMS = True
                                    LIM_LINE = SUB_LINES(u)
                                    LIM_INDEX = 0
                                    'Exit For
                                    GoTo EXIT_LOOP3
                                ElseIf d = 0 And v > 0 And MODE_FLAG = False And goto_flag > 0 And SUB_FOUND = False Then
                                    If InStr(1, SUB_LINES(u), Trim(Get_LineNum(DLOG_LINE_COMM))) > 0 Then 'removed 9/25/18 - just check if the variables match between dlog and lims
                                        PREV_LINE_LIMS = True
                                        LIM_LINE = SUB_LINES(u)
                                        LIM_INDEX = 0
                                        'Exit For
                                        GoTo EXIT_LOOP3
                                    End If
                                ElseIf d = 0 And v > 0 And MODE_FLAG = False And SUB_FOUND = True And (lim_flag > 0 Or goto_flag > 0) Then
                                    PREV_LINE_LIMS = True
                                    LIM_LINE = SUB_LINES(u)
                                    LIM_INDEX = 0
                                    'Exit For
                                    GoTo EXIT_LOOP3
                                ElseIf MODE_FLAG = True And v > 0 And lim_flag > 0 Then 'IF MODEX=X THEN LIMITS THEN FAIL
                                    ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
                                    LIM_LINE_ARR1(LIM_INDEX) = SUB_LINES(u)
                                    LIM_INDEX = LIM_INDEX + 1
                                    GoTo NEXT_LINE3 ' lim line already found, dont care about succeeding \
                                'ElseIf s > 0 And MODE_FLAG = True And v > 0 And goto_flag > 0 And fail_flag = True Then 'IF MODEX=X THEN LIMITS THEN GO TO
                                ElseIf MODE_FLAG = True And v > 0 And goto_flag > 0 Then 'IF MODEX=X THEN LIMITS THEN GO TO
                                    ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
                                    LIM_LINE_ARR1(LIM_INDEX) = SUB_LINES(u)
                                    LIM_INDEX = LIM_INDEX + 1
                                    GoTo NEXT_LINE3
                                End If
                                If LIM_INDEX > 0 And v = 0 And SUB_FOUND = True Then
                                    GoTo EXIT_LOOP3
                                End If
NEXT_LINE3:
                            Next u 'next sub line
                        
                        End If
                        
                    End If ' valid_str(k)

                Next k

                'exit when 30 lines were already scanned upwards or "TEST #" string is found
                line_counter = line_counter + 1
                If line_counter > 200 Or q > 0 Or (SUB_FOUND = True And LIM_INDEX > 0) Then Exit For
            Next i
EXIT_LOOP3: 'already found
        LIM_LINE_COMM = LIM_LINE
        End If 'if LIM_LINE is blank
    End If
    
'STA CLARA FORMAT
    If InStr(1, LIM_LINE, "X(L)") <> 0 Or InStr(1, LIM_LINE, "Y(L)") <> 0 Then
        'look for "L=#" which is the pointer to the limits data/array
        line_counter = 0
        For i = current_line To LBound(line_array) Step -1
            line_counter = line_counter + 1
            search_line = Trim(line_array(i))
            
            '1.1.2.7
            Call Reduce_Spaces(search_line, search_line)
            
            'get valid strings only
            'Call Mode_Filter(search_line, search_line) ' removes unwanted MODES
            REM_Check (search_line)
            For k = 0 To UBound(VALID_STR)
                Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES - 1.0.7.0
                s = InStr(1, VALID_STR(k), "L=")
                If s > 0 Then
                    'get the L=# line
                    key = VALID_STR(k)
                    key = Mid(key, s, Len(key) - s + 1)
                    l = Trim(Strip(key, True)) ' get the number only
                    If l <> "" Then
                        For d = 0 To UBound(LIMITS_DATA_ARR)
                            If l = LIMITS_DATA_ARR(d, 0) Then
                                'IF A>X(L) OR A<Y(L) THEN FAIL
                                If LIMITS_DATA_ARR(d, 1) <> "" Then
                                    LIM_LINE = Replace(LIM_LINE, "X(L)", LIMITS_DATA_ARR(d, 1))
                                End If
                                If LIMITS_DATA_ARR(d, 2) <> "" Then
                                    LIM_LINE = Replace(LIM_LINE, "Y(L)", LIMITS_DATA_ARR(d, 2))
                                End If
                                last_L = l
                                GoTo EXIT_LOOP4
                            End If
                        Next d
                    End If
                End If
                'removed, as some programs use the previous L
                'If InStr(1, search_line, "TEST #") > 0 Or line_counter > 50 Then GoTo EXIT_LOOP4
            Next k
        Next i
    
    End If
EXIT_LOOP4:

'***************************************************** search lim line downwards *************************************************************

    If LIM_LINE = "" And DLOG_LINE <> "" And LIM_INDEX = 0 Then 'last search
    
        'var2dlog = ""
        limit_line = ""
        line_counter = 0
        k = 0
        d = 0
       
        d = InStr(1, limit_line, var2dlog)
        If d > 0 And d < Len(DLOG_LINE) Then
            LIM_LINE = limit_line
        End If
        
        'if limit was found on the same line as the dlog string and dlog is later than limit
        t = InStr(1, strline, limit_line)
        s = InStr(1, strline, DLOG_LINE)
        If limit_line <> "" And t < s Then
            LIM_LINE = limit_line
        Else
            LIM_LINE = ""
        End If
        
        'DLOG_LINE_COMM = DLOG_LINE
        'DLOG_LINE = Getstring(DLOG_LINE, """")
        
        '                   A                             C12                      A(1)                           B(23)                    B(123)                       B1(123)                            B12(123)
        'If var2dlog Like "[A-Z]" Or var2dlog Like "[A-Z][0-9]" Or var2dlog Like "[A-Z]##" Or var2dlog Like "[A-Z](#)" Or var2dlog Like "[A-Z](##)" Or var2dlog Like "[A-Z](###)" Or var2dlog Like "[A-Z]#(###)" Or var2dlog Like "[A-Z]##(###)" Or var2dlog Like "[A-Z]-[A-Z]" Then
        If var2dlog <> "" Then
        
            For i = current_line + 1 To UBound(line_array) 'Step -1
            
                If Cancel_Exec = True Then
                    tbox_output = vbCrLf & vbCrLf & "==============================" _
                                         & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                         & vbCrLf & "==============================" & vbCrLf
                    If CANCELED_Displayed = False Then
                        Post parser_main.output_log, vbCrLf & tbox_output, False
                        CANCELED_Displayed = True
                    End If
                    DoEvents
                    Exit Function
                End If
            
                search_line = Trim(line_array(i))

                If search_line <> "" Then Call Reduce_Spaces(search_line, search_line)
                
                'Skip line when linenum is marked/filtered line number - 1.1.4.0
                If LINE_SKIP = True Then
                marked = Trim(Get_LineNum(search_line))
                    If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
                        For mi = 0 To UBound(FILTERED_TNUMS)
                            If marked <> "" Then
                                If FILTERED_TNUMS(mi) = marked Then
                                    'Skip
                                    GoTo NEXT_LINE5
                                End If
                            End If
                        Next mi
                    End If
                End If
                               
                REM_Check (search_line)
                
                q = 0
                
                For k = 0 To UBound(VALID_STR)
                
                    'q = q + InStr(1, VALID_STR(k), " TEST #") + InStr(1, VALID_STR(k), " TEST  #") 'Redundant
                
                    Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES - 1.0.7.0
                    
                    '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "TEST #") 'added loop termination
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE MM SLOW AVERAGE INTO " & var2dlog) '1.1.2.7
                    q = q + InStr(1, VALID_STR(k), "MEASURE COUNTER INTO " & var2dlog) '1.1.2.7
                    'If InStr(1, line_array(i - 1), " GO TO ") <> 0 And CONDITIONAL_DLOG = False _
                        And InStr(1, VALID_STR(k), "DLOG " & var2dlog) <> 0 Then CONDITIONAL_DLOG = True
                    'terminate as well if var2dlog came from an equation + 1.1.5.8: skip q+1 if line is dlog line
                    If InStr(1, VALID_STR(k), var2dlog & "=") > 0 And InStr(1, VALID_STR(k), " IF ") = 0 And InStr(1, VALID_STR(k), " THEN ") = 0 _
                       And InStr(1, VALID_STR(k), "DLOG ") = 0 And InStr(1, VALID_STR(k), Chr(34)) = 0 Then q = q + 1
                    
                    '1.1.2.7
                    'no need to process the line if the line does not contain "<" or ">".
                    
                    If InStr(1, search_line, ">") = 0 And InStr(1, search_line, "<") = 0 Then
                        GoTo NEXT_LINE5
                    End If
                
                    If VALID_STR(k) <> "" Then
                        
                        'terminate search if "INTO " & var2dlog is detected or TEST # is found meaning it's the beginning of another test block
                        'terminate also if "DLOG " & var2dlog is detected
                        
                        If InStr(1, VALID_STR(k), " TEST # ") > 0 Then 'Or InStr(1, VALID_STR(k), " TEST  # ") > 0 Then - removed since reduce_spaces is already added (1.1.2.7)
                            GoTo EXIT_LOOP5
                        End If
                        'If InStr(1, VALID_STR(k), " INTO " & var2dlog) > 0 Or InStr(1, VALID_STR(k), " INTO  " & var2dlog) > 0 Or (1.1.2.7)
                        If InStr(1, VALID_STR(k), " INTO " & var2dlog) > 0 Or _
                            InStr(1, VALID_STR(k), " " & var2dlog & "=") > 0 Or InStr(1, VALID_STR(k), " " & var2dlog & " =") > 0 Then
                            GoTo EXIT_LOOP5
                        End If
                        If InStr(1, VALID_STR(k), " DLOG " & var2dlog & " ") > 0 Or InStr(1, VALID_STR(k), " DLOG  " & var2dlog & " ") > 0 Then
                            'clear LIM_LINE since any LIM_LINE detected prior DLOG call is that of the latter DLOG
                            LIM_LINE = ""
                            LIM_INDEX = 0
                            Erase LIM_LINE_ARR1
                            GoTo EXIT_LOOP5
                        End If
                            
                        MODE_FLAG = False ' init
                        '============== search strings for conditional lines ====================
                        'Check if the line contains MODE = 1,2,3 etc
                        mode_keys = Array("MODE1", "MODE2", "MODE3", "MODE4")
                        For Each key In mode_keys
                        s = InStr(1, VALID_STR(k), key)
                            If s > 0 And Len(key) < Len(VALID_STR(k)) Then
                                IS_MODE = True
                            Else
                                IS_MODE = False
                            End If
                            MODE_FLAG = MODE_FLAG Or IS_MODE
                        Next key
                                               
                        'Look for FAIL key only
'                        key = "FAIL"
'                        s = InStr(1, line_array(current_line - 1), key)
'                        If s > 0 And InStr(1, line_array(current_line - 1), " THEN ") = 0 And InStr(1, line_array(current_line - 1), " IF ") = 0 Then
'                            'str_len = s + Len(key) - 1 'line length if FAIL has no succeeding texts
'                            fail_flag = True
'                        Else
'                            fail_flag = False
'                        End If
                        
                        goto_flag = InStr(1, VALID_STR(k), " GO TO ") '+ InStr(1, VALID_STR(k), " GO  TO ") - removed since reduce_spaces is already added (1.1.2.7)
                        d = InStr(1, VALID_STR(k), "DLOG ") '1.1.2.7 - removed the space leading DLOG
                        v = InStr(1, VALID_STR(k), " " & var2dlog & ">") + InStr(1, VALID_STR(k), " " & var2dlog & "<") _
                            + InStr(1, VALID_STR(k), " " & var2dlog & " <") + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ">") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " <") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & " >") _
                            + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<") + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">") _
                            + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & " <") + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & " >") _
                            + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & " <") + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & " >") _
                            + InStr(1, VALID_STR(k), "ABS" & var2dlog & ">") + InStr(1, VALID_STR(k), "ABS" & var2dlog & "<") 'IF ABS(A-B)>20MV THEN FAIL if var2dlog is (A-B) - 1.0.6.8

                        If v > 0 And goto_flag > 0 Then '1.1.4.0
                            'get the line_num of DLOG and this LimLine.
                            'if the limline goes to a linenum greater than the DLOG line then skip this line.
                            Call get_goto_line(VALID_STR(k), goto_line_num)
                            If IsNumeric(dlog_linenum) And IsNumeric(goto_line_num) Then
                                If (CLng(goto_line_num)) > (CLng(dlog_linenum)) Then GoTo NEXT_LINE5
                            End If
                        End If

                        lim_flag = InStr(1, VALID_STR(k), " THEN FAIL") + InStr(1, VALID_STR(k), " THEN  FAIL")
                        If d = 0 And v > 0 And MODE_FLAG = False And lim_flag > 0 Then
                            'PREV_LINE_LIMS = True
                            LIM_LINE = VALID_STR(k)
                            LIM_INDEX = 0
                            'Exit For
                            'GoTo EXIT_LOOP5
                        ElseIf s > 0 And MODE_FLAG = True And v > 0 And lim_flag > 0 Then 'IF MODEX=X THEN LIMITS THEN GO TO
                            ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
                            LIM_LINE_ARR1(LIM_INDEX) = VALID_STR(k)
                            LIM_INDEX = LIM_INDEX + 1
                            GoTo NEXT_LINE5: ' lim line already found, dont care about succeeding "\"
                        ElseIf s > 0 And MODE_FLAG = True And v > 0 And goto_flag > 0 And fail_flag = True Then 'IF MODEX=X THEN LIMITS THEN FAIL
                            ReDim Preserve LIM_LINE_ARR1(LIM_INDEX)
                            LIM_LINE_ARR1(LIM_INDEX) = VALID_STR(k)
                            LIM_INDEX = LIM_INDEX + 1
                            GoTo NEXT_LINE5: ' lim line already found, dont care about succeeding "\"
                        End If
                        
'                        If LIM_INDEX > 0 And v = 0 Or (lim_flag = 0 Or goto_flag = 0) Then
'                            GoTo EXIT_LOOP5
'                        End If
                    
                    End If

                Next k
NEXT_LINE5:
                line_counter = line_counter + 1
                If line_counter > 100 Or q > 0 Then Exit For
                'If line_counter > 50 Then Exit For
            Next i
EXIT_LOOP5:
        
        If LIM_LINE <> "" Then LIM_LINE_COMM = LIM_LINE
        End If
    End If 'if LIM_LINE is blank

'******************************************************** downward search end ****************************************************************
       
    If VAR2DLOG_COMMENT = "" Then
        VAR2DLOG_COMMENT = var2dlog
    End If
        
    '1.0.8.7 - modified so to avoid error when index > 0 but actual array is empty
    If LIM_INDEX <> 0 And IsVarArrayEmpty(LIM_LINE_ARR1) = False Then
        LIM_LINE_ARR2 = RemoveDupesColl(LIM_LINE_ARR1)
    Else
        LIM_INDEX = 0
    End If
    
'    If SUB_LINES_INDEX <> 0 Then
'        For i = 0 To UBound(SUB_LINES)
'            SUB_LINES(i) = ""
'        Next i
'    End If
    
    If IsVarArrayEmpty(LIM_LINE_ARR1) = False Then Erase LIM_LINE_ARR1
    If IsVarArrayEmpty(SUB_LINES) = False Then Erase SUB_LINES
    
    VAR2DLOG_ORIG = VAR2DLOG_COMMENT
    CURR_VAR2DLOG = VAR2DLOG_COMMENT ' 1.1.7.2

End Function

