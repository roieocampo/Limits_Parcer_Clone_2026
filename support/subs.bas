Attribute VB_Name = "subs"
Option Explicit
Public MODE1_LINE As String
Public MODE2_LINE As String
Public MODE3_LINE As String
Public MODE4_LINE As String

Public Function goto_sub(ByVal goto_number As String, ByVal line_array As Variant, ByVal curr_line As Long)
    
    Dim x As Long, Line As Variant, s As Integer, t As Integer, linenum As String, linenum_sub As String
    Dim valid_string() As String, j As Long, sub_line_arr() As Variant, i As Integer
    Dim max_lines As Integer, counter As Integer, m As Long, sub_line As String
    
    max_lines = 200
    s = 0
    t = 0
    j = 0
    
    'search the sub for the line number
    'For x = curr_line To UBound(line_array)
    For x = LBound(line_array) To UBound(line_array) ' 1.1.1.2 - change start of search into the beginning of program.
    
        Line = Trim(line_array(x)) 'remove leading and trailing spaces
        
        linenum = Trim(Get_LineNum(Line)) 'get line number of current string line
        
        If linenum = Trim(goto_number) Then
        
            SUB_FOUND = True
           
            counter = 0
            For m = x To UBound(line_array)
        
                counter = counter + 1
                
                sub_line = Trim(line_array(m))
                
                Call Mode_Filter(sub_line, sub_line) ' added 3/1/19
                
                valid_string = Split(sub_line, "\")
                
                For i = 0 To UBound(valid_string)
                
                    s = InStr(1, valid_string(i), "REM ") + InStr(1, valid_string(i), "REMDLOG ") + InStr(1, valid_string(i), "REMIF ") _
                            + InStr(1, valid_string(i), "REMMODE")
                    If s > 0 Then
                        valid_string(i) = "" ' blank the string if REM is detected
                    Else
                        'add the linenum to the beginning of the valid_str - 1.0.5.3
                        linenum_sub = Trim(Get_LineNum(line_array(m)))
                        If i > 0 And valid_string(i) <> "" Then valid_string(i) = linenum_sub & "  " & valid_string(i)
                    End If
                    
                    If valid_string(i) <> "" Then
                        
                        'put succeeding lines with <, >, into an Array
                        ReDim Preserve sub_line_arr(j)
                        sub_line_arr(j) = Trim(valid_string(i))
                        j = j + 1
                        
                        t = InStr(1, valid_string(i), "RETURN")
                        If t > 0 And (t + 5) <= Len(valid_string(i)) + 3 Or counter >= max_lines Then
                            GoTo EXIT_SEARCH
                        End If
                    
                    End If
                
                Next i 'valid string
            
            Next m 'sub line search
        
        End If 'if goto line num was found
    
    Next x 'next line of the line array

EXIT_SEARCH:

    If j > 0 Then
        SUB_LINES = RemoveDupesColl(sub_line_arr)
        SUB_LINES_INDEX = j
    Else
        SUB_LINES_INDEX = 0
    End If
    
    'restart search upwards
    If SUB_LINES_INDEX = 0 Then
    
        'search the sub for the line number
        For x = curr_line To LBound(line_array) Step -1
        
            Line = Trim(line_array(x)) 'remove leading and trailing spaces
            
            linenum = Trim(Get_LineNum(Line)) 'get line number of current string line
            
            If linenum = Trim(goto_number) Then
            
                SUB_FOUND = True
            
                For m = curr_line To UBound(line_array)
            
                    counter = counter + 1
                    
                    sub_line = Trim(line_array(m))
                    
                    valid_string = Split(Line, "\")
                    
                    For i = 0 To UBound(valid_string)
                
                        s = InStr(1, valid_string(i), "REM ") + InStr(1, valid_string(i), "REMDLOG ") + InStr(1, valid_string(i), "REMIF ") _
                                + InStr(1, valid_string(i), "REMMODE")
                        If s > 0 Then
                            valid_string(i) = "" ' blank the string if REM is detected
                        Else
                            'add the linenum to the beginning of the valid_str - 1.0.5.3
                            linenum_sub = Trim(Get_LineNum(line_array(m)))
                            If i > 0 And valid_string(i) <> "" Then valid_string(i) = linenum_sub & "  " & valid_string(i)
                        End If
                        
                        If valid_string(i) <> "" Then
                            
                            'put succeeding lines with <, >, into an Array
                            ReDim Preserve sub_line_arr(j)
                            sub_line_arr(j) = Trim(valid_string(i))
                            j = j + 1
                            
                            t = InStr(1, valid_string(i), "RETURN")
                            If t > 0 And (t + 5) <= Len(valid_string(i)) + 3 Or counter >= max_lines Then
                                GoTo EXIT_SEARCH2
                            End If
                        
                        End If
                    
                    Next i 'valid string
                
                Next m 'sub line search
            
            End If 'if goto line num was found
        
        Next x 'next line of the line array
    
    End If
    
EXIT_SEARCH2:

    If j > 0 Then
        SUB_LINES = RemoveDupesColl(sub_line_arr)
        SUB_LINES_INDEX = j
    Else
        SUB_LINES_INDEX = 0
    End If
    
    Erase line_array 'remove the contents of the variant array to save memory

End Function

Public Function get_goto_line(ByVal strline As String, GOTO_LINENUM As String)

    Dim s As Integer, t As Integer, u As Integer, i As Integer
    Dim split_str() As String, d As Integer, v As Integer
    
    'sample line of go sub:
    '18915    GO SUB 20500 \ REM CHECK LIMIT
    s = InStr(1, strline, "GO SUB") + InStr(1, strline, "GO  SUB")
    t = InStr(1, strline, "GO")
    u = InStr(1, strline, "SUB")
    v = InStr(1, strline, " TO ")
    
    If s > 0 Or (t < u And (t <> 0 And u <> 0)) And v = 0 Then
    
        'get the line number which is pointed by the goto
        split_str() = Split(strline)
        
        For i = 0 To UBound(split_str)
            If split_str(i) <> "" Then
                If Trim(split_str(i)) = "SUB" Then
                    'start count
                    d = 1
                End If
                If d > 0 Then d = d + 1
                If d = 3 Then
                    GOTO_LINENUM = split_str(i) 'index of goto_line
                    If InStr(1, GOTO_LINENUM, "\") > 0 Then 'ver 1.1.1.1 should have used the REM_CHECK function to split a line to multiple lines
                        u = InStr(1, GOTO_LINENUM, "\")
                        'GOTO_LINENUM = Replace(GOTO_LINENUM, "\", "")
                        GOTO_LINENUM = Mid(GOTO_LINENUM, 1, u - 1)
                    End If
                    Exit For 'goto number already found - 1.1.2.4
                End If
            End If
        Next i
        
    ElseIf s > 0 Or (t < v And (t <> 0 And v <> 0)) And u = 0 Then 'added on 1.1.4.0
        
        split_str() = Split(strline)
        
        For i = 0 To UBound(split_str)
            If split_str(i) <> "" Then
                If Trim(split_str(i)) = "TO" Then
                    'start count
                    d = 1
                End If
                If d > 0 Then d = d + 1
                If d = 3 Then
                    GOTO_LINENUM = split_str(i) 'index of goto_line
                    If InStr(1, GOTO_LINENUM, "\") > 0 Then 'ver 1.1.1.1 should have used the REM_CHECK function to split a line to multiple lines
                        v = InStr(1, GOTO_LINENUM, "\")
                        'GOTO_LINENUM = Replace(GOTO_LINENUM, "\", "")
                        GOTO_LINENUM = Mid(GOTO_LINENUM, 1, v - 1)
                    End If
                    Exit For 'goto number already found - 1.1.2.4
                End If
            End If
        Next i
        
    Else
        GOTO_LINENUM = ""
    End If
    
    If InStr(1, GOTO_LINENUM, ",") <> 0 Then GOTO_LINENUM = "" '1.1.8.1

End Function
'1.1.0.9
Public Function Get_GOTO_LineNum(ByVal strline As String, GOTO_LINENUM As String)

    Dim s As Integer, t As Integer, u As Integer, i As Integer
    Dim split_str() As String, d As Integer
    
    'sample line of go sub:
    '18915    GO SUB 20500 \ REM CHECK LIMIT
    s = InStr(1, strline, "GO TO") + InStr(1, strline, "GO  TO")
    t = InStr(1, strline, "GO")
    u = InStr(1, strline, "TO")
    
    If s > 0 Or (t < u And (t <> 0 And u <> 0)) Then
    
        'get the line number which is pointed by the goto
        split_str() = Split(strline)
        
        For i = 0 To UBound(split_str)
            If split_str(i) <> "" Then
                If Trim(split_str(i)) = "TO" Then
                    'start count
                    d = 1
                End If
                If d > 0 Then d = d + 1
                If d = 3 Then
                    GOTO_LINENUM = split_str(i) 'index of goto_line
                End If
            End If
        Next i
    Else
        GOTO_LINENUM = ""
    End If
    
    If InStr(1, GOTO_LINENUM, ",") <> 0 Then GOTO_LINENUM = "" '1.1.8.1

End Function

Public Function save_current_folder(current_dir As String)

    Dim FilePath As String

    Dim fso As FileSystemObject
    Set fso = New FileSystemObject
    Dim fileStream As TextStream
    
    On Error GoTo ErrHandler

    FilePath = CStr(Environ("USERPROFILE") & "\AppData\Local\Temp\parser_temp.dat")
    
    Set fileStream = fso.CreateTextFile(FilePath)
    fileStream.WriteLine current_dir
    
    'Close
    fileStream.Close

ErrHandler:
    Exit Function

End Function

Public Function read_prev_dir()

    Dim FilePath As String
    Dim prev_dir As String
    Dim TextLine As String
    
    On Error GoTo ErrHandler
    
    FilePath = CStr(Environ("USERPROFILE") & "\AppData\Local\Temp\parser_temp.dat")
    
    Open FilePath For Input As #1
    
    Do Until EOF(1)
        Line Input #1, TextLine
        prev_dir = prev_dir + TextLine
    Loop
    
    Close #1
    
ErrHandler:
    
    PREV_FOLDER = prev_dir
    parser_main.dir_input = prev_dir
    limit_generator.dir_input.value = prev_dir

End Function

' Log user usage for monitoring to improve app
Public Function log_user(filename As Variant, duration As String, num_tests As String, run_type As String, lim_lines As String, lines_scanned As String)

    Dim username As String
    Dim use_date As Date
    Dim log_location As String
    Dim ltc_log_location As String
    Dim log1 As String
    Dim log2 As String
    
    'On Error GoTo ErrHandler
    On Error Resume Next
    
    If other_options.app_improvement.value = False Then Exit Function '1.1.7.4
    
    username = Environ("USERNAME")
    If username = "JPalon" And DEBUG_RUN = True Then
        log_location = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\Program Parser\parser_debug_log.dat"
    Else
        log_location = "\\adgtusr1\Local Files\ENGINEER\jpalon\parser_log.dat"
        ltc_log_location = "\\adgtusr1\Local Files\ENGINEER\jpalon\parser_log.dat"
        'log_location = "\\ADGTSECAD1\ltxlimit$\logs\parser_log.dat"
        'ltc_log_location = "\\ADGTSECAD1\ltxlimit$\logs\parser_log.dat"
        
    End If
    
    If STOP_WHEN_FOUND = False Then Nth = "N/A"
    
    Open log_location For Append As #2
    
    log1 = CStr(Now) + ", User: " + username + ", Program: " + filename + ", Duration: " + duration + ", LinesScanned: " + lines_scanned + ", TestsFound: " + num_tests + ", LimLines: " + lim_lines + ", AppVer: " + APP_VERSION + ", ParseType: " + run_type
    log2 = ", MODE1: " + Mode1 + ", MODE2: " + Mode2 + ", MODE3: " + Mode3 + ", MODE4: " + Mode4 + ", Direction: " + SEARCH_DIRECTION + ", MatchUnits: " + CStr(SUB_MATCH_UNITS) + ", N: " + CStr(Nth) + ", ModeAutoDetection: " + CStr(AUTODETECT_MODE) + ", TotalLimits: " + CStr(TOTAL_LIMITS)
    
    Write #2, log1 + log2
    Close #2
    
    If DEBUG_RUN = False Then
        
        'Message - Prelogging
        tbox_output = "Logging program stats to the database (for app improvement), please wait ..."
        Post parser_main.output_log, tbox_output, True
        DoEvents
        
        If Error <> "" Then
            Err.clear
            Open ltc_log_location For Append As #3
            Write #3, log1 + log2
            Close #3
        End If
    
        'Notify thru email only when error is encountered when writing to the log file.
        If Error <> "" Then Call Notify_Julz(False, False, log1, log2)
        If username = "JPalon" Then 'only do the backup when I use it
            FileCopy "\\adgtusr1\Local Files\ENGINEER\jpalon\parser_log.dat", _
                "\\JPALON-L02\Users\jpalon\OneDrive - Analog Devices, Inc\Public\Parser_Log\parser_log_" & _
                  Format(Now, "yyyy-mm-dd_hh-mm-ss") & ".dat"
        End If
              
        'Message - Post Log
        tbox_output = " - Done."
        Post parser_main.output_log, tbox_output & vbCrLf, False
        DoEvents
    
    End If
    
'ErrHandler:
    
    Close #2
    Exit Function
    
End Function

' Log user usage for monitoring to improve app
Public Function log_user_lim_gen(ByVal filename As String, ByVal sheet As String, ByVal no_of_tests As Integer)

    Dim username As String
    Dim use_date As Date
    Dim log_location As String
    Dim ltc_log_location As String
    Dim log1 As String
    'Dim log2 As String
    
    'On Error GoTo ErrHandler
    On Error Resume Next
    
    If other_options.app_improvement.value = False Then Exit Function '1.1.7.4
    
    username = Environ("USERNAME")
    If username = "JPalon" And DEBUG_RUN = True Then
        log_location = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\limgen_log.dat"
    Else
        log_location = "\\ADGTSECAD1\ltxlimit$\logs\limgen_log.dat"
        ltc_log_location = "\\ADGTSECAD1\ltxlimit$\logs\limgen_log.dat"
    End If
    
    Open log_location For Append As #2
    
    log1 = CStr(Now) + ", User: " + username + ", Filename: " + filename + ", Sheet: " + sheet + ", No of tests: " + CStr(no_of_tests)
    
    Write #2, log1
    Close #2
    
    If DEBUG_RUN = False Then
        Open ltc_log_location For Append As #3
        Write #3, log1
        Close #3
    End If
    
    If DEBUG_RUN = False And username = "JPalon" Then
        FileCopy "\\ADGTSECAD1\ltxlimit$\logs\limgen_log.dat", _
            "\\jpalon-l01\public\Parser_Log\limgen_log_" & _
              Format(Now, "yyyy-mm-dd_hh-mm-ss") & ".dat"
    End If
    
ErrHandler:
    
    Close #2
    Exit Function
    
End Function

Sub check_for_latest_version()
    
'    On Error GoTo ErrHandler
'
'    Dim File    As Variant
'    Dim Files   As Variant
'    Dim path    As Variant
'    Dim Folder  As Object
'    Dim ADI_Path As Variant
'    Dim LTC_Path As Variant
'
'    ADI_Path = "\\ADGTusr1\local Files\ENGINEER\jpalon"
'    LTC_Path = "\\tellus\Pedata\jpalon"
'
'    ' Open the folder using it's path.
'    With CreateObject("Shell.Application")
'        Set Folder = .Namespace(ADI_Path)
'    End With
'
'    ' Check that the folder exists.
'    If Folder Is Nothing Then
'        ' Open the folder using it's path.
'        With CreateObject("Shell.Application")
'            Set Folder = .Namespace(LTC_Path)
'        End With
'        If Folder Is Nothing Then
'            MsgBox "Couldn't reach download folder. Please check if you are connected to ADI's network.", vbInformation, "Download Location Unavailable"
'        Else
'            Call Shell("explorer.exe" & " " & "\\tellus\Pedata\jpalon", vbNormalFocus)
'        End If
'    Else
'        Call Shell("explorer.exe" & " " & ADI_Path, vbNormalFocus)
'        Exit Sub
'    End If
'
'ErrHandler:

On Error GoTo ErrHandler
    
    Dim IE As Object, HTMLDoc As Object, URL$
    Set IE = CreateObject("internetexplorer.application")
    URL = "http://adgtsecad1.ad.analog.com/ltxlimit/download"
    With IE
        .navigate (URL)
        .Visible = True
    End With
        
ErrHandler:

End Sub

'Trying to mark out limit variables that do not match the MODE selected. Line numbers are the ones being collected in the FILTERED_TNUMS array.
Public Function mark_filtered_modes(ByVal goto_number As String, ByVal line_array As Variant, Optional sub_or_to As String)

    Dim x As Long, counter As Integer, i As Long, Line As Variant, m As Integer, k As Integer
    Dim linenum As String, valid_string() As String, j As Integer, s As Integer, marked As String
    
    i = 0
    j = 0
    m = 0
    'k = 0

    For x = 0 To UBound(line_array)
    
        Line = Trim(line_array(x)) 'remove leading and trailing spaces
        
        linenum = Trim(Get_LineNum(Line)) 'get line number of current string line
        
        If linenum = Trim(goto_number) Then
        
                'counter = counter + 1
                
                For i = x + 1 To UBound(line_array)
                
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
                
                    valid_string = Split(line_array(i), "\")
                    marked = Trim(Get_LineNum(Trim(line_array(i))))
                    
                    For j = 0 To UBound(valid_string)
                
                        s = InStr(1, valid_string(j), "REM ") + InStr(1, valid_string(j), "REMDLOG ") + InStr(1, valid_string(j), "REMIF ") _
                                + InStr(1, valid_string(j), "REMMODE")
                        If s > 0 Then
                            valid_string(j) = marked & " " ' blank the string if REM is detected
                        End If
                        
                        If valid_string(j) <> "" Then
                            
                            '1.1.4.0 - moved termination before marking the target line num
                            If sub_or_to = "GOTO" Then
                                If InStr(1, valid_string(j), " GO TO") > 0 And InStr(1, valid_string(j), " ON ") = 0 And InStr(1, valid_string(j), " THEN ") = 0 Then
                                    GoTo EXIT_SEARCH
                                End If
                            Else 'default to SUB/RETURN
                                'If InStr(1, valid_string(j), " RETURN") > 0 Or (InStr(1, valid_string(j), "REM#@#LB") > 0 And i > x) Then
                                If InStr(1, valid_string(j), " RETURN") > 0 Or (marked = sub_or_to And i > x And sub_or_to <> "") Or InStr(1, valid_string(j), " STOP") > 0 Then '1.1.4.0
                                    GoTo EXIT_SEARCH
                                End If
                            End If
                            
                            ReDim Preserve FILTERED_TNUMS(MODE_FILTER_CNTR)
                            'marked = Trim(Get_LineNum(Trim(valid_string(j))))
                            
                            '1.0.7.7
                            If j > 0 Then 'attach the line number to valid string
                                valid_string(j) = marked & "  " & valid_string(j)
                            End If
                            
                            k = 0
                            For m = 0 To UBound(FILTERED_TNUMS)
                                                  
                                If marked <> "" Then
                                    If FILTERED_TNUMS(m) = marked Then
                                        k = k + 1
                                    End If
                                End If

                            Next m
                            
                            If k = 0 And marked <> "" Then
                                FILTERED_TNUMS(MODE_FILTER_CNTR) = marked
                                MODE_FILTER_CNTR = MODE_FILTER_CNTR + 1
                            End If
                            
'                            If sub_or_to = "GOTO" Then
'                                If InStr(1, valid_string(j), " GO TO") > 0 Then
'                                    GoTo EXIT_SEARCH
'                                End If
'                            Else 'default to SUB/RETURN
'                                'If InStr(1, valid_string(j), " RETURN") > 0 Or (InStr(1, valid_string(j), "REM#@#LB") > 0 And i > x) Then
'                                If InStr(1, valid_string(j), " RETURN") > 0 Or (marked = sub_or_to And i > x And sub_or_to <> "") Then '1.1.4.0
'                                    GoTo EXIT_SEARCH
'                                End If
'                            End If
                        End If
                        
                    Next j
                
                Next i
                         
        End If
    
    Next x
    
EXIT_SEARCH:

    Erase line_array 'remove the contents of the variant array to save memory

End Function

'Trying to mark out limit variables that do not match the MODE selected. Line numbers are the ones being collected in the FILTERED_TNUMS array.
Public Function Unmark_filtered_modes(ByVal goto_number As String, ByVal line_array As Variant, Optional sub_or_to As String)

    Dim x As Long, counter As Integer, i As Long, Line As Variant, m As Integer, k As Integer
    Dim linenum As String, valid_string() As String, j As Integer, s As Integer, marked As String
    
    i = 0
    j = 0
    m = 0
    'k = 0

    For x = 0 To UBound(line_array)
    
        Line = Trim(line_array(x)) 'remove leading and trailing spaces
        
        linenum = Trim(Get_LineNum(Line)) 'get line number of current string line
        
        If linenum = Trim(goto_number) Then
        
                'counter = counter + 1
                
                For i = x To UBound(line_array)
                
                    valid_string = Split(line_array(i), "\")
                    marked = Trim(Get_LineNum(Trim(line_array(i))))
                    
                    For j = 0 To UBound(valid_string)
                
                        s = InStr(1, valid_string(j), "REM ") + InStr(1, valid_string(j), "REMDLOG ") + InStr(1, valid_string(j), "REMIF ") _
                                + InStr(1, valid_string(j), "REMMODE")
                        If s > 0 Then
                            valid_string(j) = "" ' blank the string if REM is detected
                        End If
                        
                        If valid_string(j) <> "" Then
                            
                            'ReDim Preserve FILTERED_TNUMS(MODE_FILTER_CNTR)
                            'marked = Trim(Get_LineNum(Trim(valid_string(j))))
                            
                            '1.0.7.7
                            If j > 0 Then 'attach the line number to valid string
                                valid_string(j) = marked & "  " & valid_string(j)
                            End If
                            
                            If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
                                For m = 0 To UBound(FILTERED_TNUMS)
                                                      
                                    If marked <> "" Then
                                        If FILTERED_TNUMS(m) = marked Then
                                            FILTERED_TNUMS(m) = "" 'unmark previously marked line number
                                        End If
                                    End If
    
                                Next m
                            End If
                            
                            If sub_or_to = "GOTO" Then
                                If InStr(1, valid_string(j), " GO TO") > 0 Then
                                    GoTo EXIT_SEARCH
                                End If
                            Else 'default to SUB/RETURN
                                If InStr(1, valid_string(j), " RETURN") > 0 Then
                                    GoTo EXIT_SEARCH
                                End If
                            End If
                        End If
                        
                    Next j
                
                Next i
                         
        End If
    
    Next x
    
EXIT_SEARCH:

    Erase line_array 'remove the contents of the variant array to save memory

End Function

Public Function Auto_Detect_Modes(ByVal line_array As Variant)

    Dim x As Long, k As Integer, s As Integer, t As Integer, j As Integer
    Dim Mode1_found As Boolean, Mode2_found As Boolean, Mode3_found As Boolean, Mode4_found As Boolean
    Dim strline As String
    
    Mode1_found = False
    Mode2_found = False
    Mode3_found = False
    Mode4_found = False
    
    Mode1 = "ALL" 'init to ALL
    Mode2 = "ALL" 'init to ALL
    Mode3 = "ALL" 'init to ALL
    Mode4 = "ALL" 'init to ALL
    
    MODE1_0 = False
    MODE1_1 = False
    MODE1_2 = False
    MODE1_3 = False
    MODE1_4 = False
    MODE1_5 = False
    MODE1_6 = False
    MODE1_ALL = False
    
    MODE2_0 = False
    MODE2_1 = False
    MODE2_2 = False
    MODE2_3 = False
    MODE2_4 = False
    MODE2_5 = False
    MODE2_6 = False
    MODE2_ALL = False
    
    MODE3_0 = False
    MODE3_1 = False
    MODE3_2 = False
    MODE3_3 = False
    MODE3_4 = False
    MODE3_5 = False
    MODE3_6 = False
    MODE3_ALL = False
    
    MODE4_0 = False
    MODE4_1 = False
    MODE4_2 = False
    MODE4_3 = False
    MODE4_4 = False
    MODE4_5 = False
    MODE4_6 = False
    MODE4_ALL = False
   
'MODE1 value
    Do While Mode1_found = False

        For x = 0 To UBound(line_array)
            
            strline = Trim(line_array(x)) 'remove leading and trailing spaces
            Call Reduce_Spaces(strline, strline) '1.1.4.0
            Call REM_Check(strline)
            
            For k = 0 To UBound(VALID_STR)
                
                If VALID_STR(k) <> "" Then
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE1=0") + InStr(1, VALID_STR(k), "MODE1 =0") + InStr(1, VALID_STR(k), "MODE1= 0") + InStr(1, VALID_STR(k), "MODE1 = 0")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "0"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE1=1") + InStr(1, VALID_STR(k), "MODE1 =1") + InStr(1, VALID_STR(k), "MODE1= 1") + InStr(1, VALID_STR(k), "MODE1 = 1")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "1"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=2
                    s = InStr(1, VALID_STR(k), "MODE1=2") + InStr(1, VALID_STR(k), "MODE1 =2") + InStr(1, VALID_STR(k), "MODE1= 2") + InStr(1, VALID_STR(k), "MODE1 = 2")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "2"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=3
                    s = InStr(1, VALID_STR(k), "MODE1=3") + InStr(1, VALID_STR(k), "MODE1 =3") + InStr(1, VALID_STR(k), "MODE1= 3") + InStr(1, VALID_STR(k), "MODE1 = 3")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "3"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=4
                    s = InStr(1, VALID_STR(k), "MODE1=4") + InStr(1, VALID_STR(k), "MODE1 =4") + InStr(1, VALID_STR(k), "MODE1= 4") + InStr(1, VALID_STR(k), "MODE1 = 4")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "4"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=5
                    s = InStr(1, VALID_STR(k), "MODE1=5") + InStr(1, VALID_STR(k), "MODE1 =5") + InStr(1, VALID_STR(k), "MODE1= 5") + InStr(1, VALID_STR(k), "MODE1 = 5")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "5"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=6
                    s = InStr(1, VALID_STR(k), "MODE1=6") + InStr(1, VALID_STR(k), "MODE1 =6") + InStr(1, VALID_STR(k), "MODE1= 6") + InStr(1, VALID_STR(k), "MODE1 = 6")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode1 = "6"
                        Mode1_found = True
                        MODE1_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                End If
                      
            Next k
                
        If x = UBound(line_array) Then Exit Do
                
        Next x
    
    Loop
    
'MODE2 value

    Do While Mode2_found = False

        For x = 0 To UBound(line_array)
            
            strline = Trim(line_array(x)) 'remove leading and trailing spaces
            Call REM_Check(strline)
            
            For k = 0 To UBound(VALID_STR)
                
                If VALID_STR(k) <> "" Then
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE2=0") + InStr(1, VALID_STR(k), "MODE2 =0") + InStr(1, VALID_STR(k), "MODE2= 0") + InStr(1, VALID_STR(k), "MODE2 = 0")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "0"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE2=1") + InStr(1, VALID_STR(k), "MODE2 =1") + InStr(1, VALID_STR(k), "MODE2= 1") + InStr(1, VALID_STR(k), "MODE2 = 1")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "1"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=2
                    s = InStr(1, VALID_STR(k), "MODE2=2") + InStr(1, VALID_STR(k), "MODE2 =2") + InStr(1, VALID_STR(k), "MODE2= 2") + InStr(1, VALID_STR(k), "MODE2 = 2")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "2"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=3
                    s = InStr(1, VALID_STR(k), "MODE2=3") + InStr(1, VALID_STR(k), "MODE2 =3") + InStr(1, VALID_STR(k), "MODE2= 3") + InStr(1, VALID_STR(k), "MODE2 = 3")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "3"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=4
                    s = InStr(1, VALID_STR(k), "MODE2=4") + InStr(1, VALID_STR(k), "MODE2 =4") + InStr(1, VALID_STR(k), "MODE2= 4") + InStr(1, VALID_STR(k), "MODE2 = 4")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "4"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=5
                    s = InStr(1, VALID_STR(k), "MODE2=5") + InStr(1, VALID_STR(k), "MODE2 =5") + InStr(1, VALID_STR(k), "MODE2= 5") + InStr(1, VALID_STR(k), "MODE2 = 5")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "5"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode2=6
                    s = InStr(1, VALID_STR(k), "MODE2=6") + InStr(1, VALID_STR(k), "MODE2 =6") + InStr(1, VALID_STR(k), "MODE2= 6") + InStr(1, VALID_STR(k), "MODE2 = 6")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode2 = "6"
                        Mode2_found = True
                        MODE2_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                End If
                      
            Next k
            
        If x = UBound(line_array) Then Exit Do
                
        Next x
    
    Loop

'MODE3 value

    Do While Mode3_found = False

        For x = 0 To UBound(line_array)
            
            strline = Trim(line_array(x)) 'remove leading and trailing spaces
            Call REM_Check(strline)
            
            For k = 0 To UBound(VALID_STR)
                
                If VALID_STR(k) <> "" Then
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE3=0") + InStr(1, VALID_STR(k), "MODE3 =0") + InStr(1, VALID_STR(k), "MODE3= 0") + InStr(1, VALID_STR(k), "MODE3 = 0")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "0"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE3=1") + InStr(1, VALID_STR(k), "MODE3 =1") + InStr(1, VALID_STR(k), "MODE3= 1") + InStr(1, VALID_STR(k), "MODE3 = 1")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "1"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=2
                    s = InStr(1, VALID_STR(k), "MODE3=2") + InStr(1, VALID_STR(k), "MODE3 =2") + InStr(1, VALID_STR(k), "MODE3= 2") + InStr(1, VALID_STR(k), "MODE3 = 2")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "2"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=3
                    s = InStr(1, VALID_STR(k), "MODE3=3") + InStr(1, VALID_STR(k), "MODE3 =3") + InStr(1, VALID_STR(k), "MODE3= 3") + InStr(1, VALID_STR(k), "MODE3 = 3")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "3"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=4
                    s = InStr(1, VALID_STR(k), "MODE3=4") + InStr(1, VALID_STR(k), "MODE3 =4") + InStr(1, VALID_STR(k), "MODE3= 4") + InStr(1, VALID_STR(k), "MODE3 = 4")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "4"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=5
                    s = InStr(1, VALID_STR(k), "MODE3=5") + InStr(1, VALID_STR(k), "MODE3 =5") + InStr(1, VALID_STR(k), "MODE3= 5") + InStr(1, VALID_STR(k), "MODE3 = 5")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "5"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode3=6
                    s = InStr(1, VALID_STR(k), "MODE3=6") + InStr(1, VALID_STR(k), "MODE3 =6") + InStr(1, VALID_STR(k), "MODE3= 6") + InStr(1, VALID_STR(k), "MODE3 = 6")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode3 = "6"
                        Mode3_found = True
                        MODE3_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                End If
                      
            Next k
            
        If x = UBound(line_array) Then Exit Do
                
        Next x
    
    Loop
    
'MODE4 value

    Do While Mode4_found = False

        For x = 0 To UBound(line_array)
            
            strline = Trim(line_array(x)) 'remove leading and trailing spaces
            Call REM_Check(strline)
            
            For k = 0 To UBound(VALID_STR)
                
                If VALID_STR(k) <> "" Then
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE4=0") + InStr(1, VALID_STR(k), "MODE4 =0") + InStr(1, VALID_STR(k), "MODE4= 0") + InStr(1, VALID_STR(k), "MODE4 = 0")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "0"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                    'Check for mode1=1 first
                    s = InStr(1, VALID_STR(k), "MODE4=1") + InStr(1, VALID_STR(k), "MODE4 =1") + InStr(1, VALID_STR(k), "MODE4= 1") + InStr(1, VALID_STR(k), "MODE4 = 1")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "1"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=2
                    s = InStr(1, VALID_STR(k), "MODE4=2") + InStr(1, VALID_STR(k), "MODE4 =2") + InStr(1, VALID_STR(k), "MODE4= 2") + InStr(1, VALID_STR(k), "MODE4 = 2")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "2"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=3
                    s = InStr(1, VALID_STR(k), "MODE4=3") + InStr(1, VALID_STR(k), "MODE4 =3") + InStr(1, VALID_STR(k), "MODE4= 3") + InStr(1, VALID_STR(k), "MODE4 = 3")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "3"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=4
                    s = InStr(1, VALID_STR(k), "MODE4=4") + InStr(1, VALID_STR(k), "MODE4 =4") + InStr(1, VALID_STR(k), "MODE4= 4") + InStr(1, VALID_STR(k), "MODE4 = 4")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "4"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode1=4
                    s = InStr(1, VALID_STR(k), "MODE4=5") + InStr(1, VALID_STR(k), "MODE4 =5") + InStr(1, VALID_STR(k), "MODE4= 5") + InStr(1, VALID_STR(k), "MODE4 = 5")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "5"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                    
                    'Check for mode4=6
                    s = InStr(1, VALID_STR(k), "MODE4=6") + InStr(1, VALID_STR(k), "MODE4 =6") + InStr(1, VALID_STR(k), "MODE4= 6") + InStr(1, VALID_STR(k), "MODE4 = 6")
                    t = InStr(1, VALID_STR(k), "REM ")
                    j = InStr(1, VALID_STR(k), "IF ")
                    If s > 0 And t = 0 And j = 0 Then
                        Mode4 = "6"
                        Mode4_found = True
                        MODE4_LINE = Trim(Get_LineNum(strline))
                        Exit Do
                    End If
                
                End If
                      
            Next k
            
        If x = UBound(line_array) Then Exit Do
                
        Next x
    
    Loop
    
    
    If Mode1 = "0" Then
        parser_main.mode1_select.value = 0
        MODE1_0 = True
    ElseIf Mode1 = "1" Then
        parser_main.mode1_select.value = 1
        MODE1_1 = True
    ElseIf Mode1 = "2" Then
        parser_main.mode1_select.value = 2
        MODE1_2 = True
    ElseIf Mode1 = "3" Then
        parser_main.mode1_select.value = 3
        MODE1_3 = True
    ElseIf Mode1 = "4" Then
        parser_main.mode1_select.value = 4
        MODE1_4 = True
    ElseIf Mode1 = "5" Then
        parser_main.mode1_select.value = 5
        MODE1_5 = True
    ElseIf Mode1 = "6" Then
        parser_main.mode1_select.value = 6
        MODE1_6 = True
    ElseIf Mode1 = "ALL" Then
        parser_main.mode1_select.value = "ALL"
        MODE1_ALL = True
    End If
    
    If Mode2 = "0" Then
        parser_main.mode2_select.value = 0
        MODE2_0 = True
    ElseIf Mode2 = "1" Then
        parser_main.mode2_select.value = 1
        MODE2_1 = True
    ElseIf Mode2 = "2" Then
        parser_main.mode2_select.value = 2
        MODE2_2 = True
    ElseIf Mode2 = "3" Then
        parser_main.mode2_select.value = 3
        MODE2_3 = True
    ElseIf Mode2 = "4" Then
        parser_main.mode2_select.value = 4
        MODE2_4 = True
    ElseIf Mode2 = "5" Then
        parser_main.mode2_select.value = 5
        MODE2_5 = True
    ElseIf Mode2 = "6" Then
        parser_main.mode2_select.value = 6
        MODE2_6 = True
    ElseIf Mode2 = "ALL" Then
        parser_main.mode2_select.value = "ALL"
        MODE2_ALL = True
    End If
    
    If Mode3 = "0" Then
        parser_main.mode3_select.value = 0
        MODE3_0 = True
    ElseIf Mode3 = "1" Then
        parser_main.mode3_select.value = 1
        MODE3_1 = True
    ElseIf Mode3 = "2" Then
        parser_main.mode3_select.value = 2
        MODE3_2 = True
    ElseIf Mode3 = "3" Then
        parser_main.mode3_select.value = 3
        MODE3_3 = True
    ElseIf Mode3 = "4" Then
        parser_main.mode3_select.value = 4
        MODE3_4 = True
    ElseIf Mode3 = "5" Then
        parser_main.mode3_select.value = 5
        MODE3_5 = True
    ElseIf Mode3 = "6" Then
        parser_main.mode3_select.value = 6
        MODE3_6 = True
    ElseIf Mode3 = "ALL" Then
        parser_main.mode3_select.value = "ALL"
        MODE3_ALL = True
    End If
    
    If Mode4 = "0" Then
        parser_main.mode4_select.value = 0
        MODE4_0 = True
    ElseIf Mode4 = "1" Then
        parser_main.mode4_select.value = 1
        MODE4_1 = True
    ElseIf Mode4 = "2" Then
        parser_main.mode4_select.value = 2
        MODE4_2 = True
    ElseIf Mode4 = "3" Then
        parser_main.mode4_select.value = 3
        MODE4_3 = True
    ElseIf Mode4 = "4" Then
        parser_main.mode4_select.value = 4
        MODE4_4 = True
    ElseIf Mode4 = "5" Then
        parser_main.mode4_select.value = 5
        MODE4_5 = True
    ElseIf Mode4 = "6" Then
        parser_main.mode4_select.value = 6
        MODE4_6 = True
    ElseIf Mode4 = "ALL" Then
        parser_main.mode4_select.value = "ALL"
        MODE4_ALL = True
    End If
    
    Erase line_array 'remove the contents of the variant array to save memory

End Function

Public Function check_for_newer_version()
    
    On Error Resume Next
    
    Dim x As Scripting.FileSystemObject
    Set x = CreateObject("scripting.filesystemobject")
    
    Dim Data()  As Byte
    Dim File    As Variant
    Dim Files   As Variant
    Dim Files_new   As Variant
    Dim File_copied As Variant
    Dim Folder  As Object
    Dim Folder_new As Object
    Dim path    As Variant
    Dim LTC_Path As Variant
    Dim GT_Path_Found As Boolean
    Dim old_version As String
    
    Dim current_version As Long
    Dim update_version As Long
    
    Dim answer As String
    Dim msg As String
    Dim save_to_path As Variant
    
    Dim wkb As Workbook
    
    On Error GoTo ErrorHandler
    
    GT_Path_Found = True
    old_version = Application.ActiveWorkbook.FullName
    
    If DEBUG_RUN = False Then
    
        path = "\\ADGTusr1\local Files\ENGINEER\jpalon\"
        LTC_Path = "\\tellus\Pedata\jpalon\"
        
        ' Open the folder using it's path.
        With CreateObject("Shell.Application")
            Set Folder = .Namespace(path)
        End With
        
        ' Check that the folder exists.
        If Folder Is Nothing Then
            GT_Path_Found = False
            With CreateObject("Shell.Application")
                Set Folder = .Namespace(LTC_Path)
            End With
            path = LTC_Path 'for the message box only
        End If
        
        If Folder Is Nothing Then
            Exit Function
        End If
    
        ' Return all files, links, and folders in the folder.
        Set Files = Folder.Items
        
        ' Filter out only text files.
        Files.Filter 64, "*.xlsm"
        
        update_version = 0
        
        For Each File In Files
            
            If InStr(1, File, "Parser") > 0 And InStr(1, File, "LTX") > 0 Then
                update_version = CLng(Replace(Strip(File, True), ".", ""))
            End If
            
            If update_version < 0 Then update_version = update_version * -1 ' to make positive in case of negative values
            
            current_version = CLng(Replace(Strip(APP_VERSION, True), ".", ""))
            
            If update_version > current_version Then
            
'                msg = "There's a newer version available. Please download " & vbCrLf & vbCrLf & "'" & File & "'" & vbCrLf & vbCrLf _
'                       & " from" & vbCrLf & vbCrLf & "'" & Path & "'" & vbCrLf & vbCrLf _
'                       & "P.S. Donations are welcome & appreciated. Thank you!"
'
'                MsgBox msg, vbInformation, "Update Check"

                answer = MsgBox("There's a newer version available. Would you like to download " & vbCrLf & vbCrLf & "'" & File & "'?" & vbCrLf & vbCrLf & "Note:" & vbCrLf & "Please always use the latest version for best results (bug fixes).", vbQuestion + vbYesNo, "Update Available")
                If answer = vbYes Then
                    
                    save_to_path = GetFolder & "\"
                    
                    download_progress.download_text.TextAlign = fmTextAlignCenter
                    download_progress.download_text.Caption = "Downloading " & vbCrLf & vbCrLf & File & vbCrLf & vbCrLf & "to location: " & vbCrLf & vbCrLf & save_to_path & vbCrLf & vbCrLf & "This window will automatically close once download is complete. Please wait...."
                    download_progress.Show (False)
                    DoEvents
                    
                    'Kill (save_to_path & "\" & File) 'ensure to delete existing copy
                    x.GetFile(path & File).Copy save_to_path & File, True
                    DoEvents
                    
                    'check if the file was downloaded successfully
                    With CreateObject("Shell.Application")
                        Set Folder_new = .Namespace(save_to_path)
                    End With
                    
                    Set Files_new = Folder_new.Items
                    
                    For Each File_copied In Files_new
                        
                        If File = File_copied Then
                            
                            download_progress.Hide
                            MsgBox "Latest version of the Parser has been successfully downloaded. Excel will now open the latest version and close the old one." & vbCrLf & vbCrLf & "Thanks. ;-)", vbInformation, "Download Successful!"
                            'Shell "C:\WINDOWS\explorer.exe """ & save_to_path & "", vbNormalFocus
                            Set wkb = Workbooks.Open(filename:=save_to_path & File_copied)
                            ThisWorkbook.Activate
                            ThisWorkbook.Close True
                            Kill old_version '1.0.5.8
                            Exit Function
                            
                        End If
                        
                    Next File_copied
                    
                    download_progress.Hide
                    MsgBox "Download failed. Please email julius.palon@analog.com to get the latest version.", vbCritical, "Download Failed!"
                    
                End If
            
            End If
            
        Next File
    
    End If

ErrorHandler:

If Error <> "" Then
    MsgBox "Download failed. Please email julius.palon@analog.com to get the latest version.", vbCritical, "Download Failed!"
End If

End Function

Public Function check_for_newer_version_from_web()
    
    On Error Resume Next
    
    Dim x As Scripting.FileSystemObject
    Set x = CreateObject("scripting.filesystemobject")
    
    Dim Data()  As Byte
    Dim File    As Variant
    Dim Files   As Variant
    Dim Files_new   As Variant
    Dim File_copied As Variant
    Dim Folder  As Object
    Dim Folder_new As Object
    Dim path    As Variant
    Dim LTC_Path As Variant
    Dim GT_Path_Found As Boolean
    Dim old_version As String
    
    Dim current_version As Long
    Dim update_version As Long
    
    Dim answer As String
    Dim msg As String
    Dim save_to_path As Variant
    
    Dim wkb As Workbook
    
    On Error GoTo ErrorHandler
    
    GT_Path_Found = True
    old_version = Application.ActiveWorkbook.FullName
    
    If DEBUG_RUN = False Then
    
        'path = "\\ADGTusr1\local Files\ENGINEER\jpalon\"
        'LTC_Path = "\\tellus\Pedata\jpalon\"
        
        path = "\\ADGTSECAD1\ltxlimit$\download"
        
        ' Open the folder using it's path.
        With CreateObject("Shell.Application")
            Set Folder = .Namespace(path)
        End With
        
        ' Check that the folder exists.
        If Folder Is Nothing Then
            GT_Path_Found = False
            With CreateObject("Shell.Application")
                Set Folder = .Namespace(LTC_Path)
            End With
            path = LTC_Path 'for the message box only
        End If
        
        If Folder Is Nothing Then
            Exit Function
        End If
    
        ' Return all files, links, and folders in the folder.
        Set Files = Folder.Items
        
        ' Filter out only text files.
        Files.Filter 64, "*.xlsm"
        
        update_version = 0
        
        For Each File In Files
            
            If InStr(1, File, "Parser") > 0 And InStr(1, File, "LTX") > 0 Then
                update_version = CLng(Replace(Strip(File, True), ".", ""))
            
                If update_version < 0 Then update_version = update_version * -1 ' to make positive in case of negative values
                
                current_version = CLng(Replace(Strip(APP_VERSION, True), ".", ""))
                
                If update_version > current_version Then
                
                    answer = MsgBox("There's a newer version available. Would you like to download " & vbCrLf & vbCrLf & "'" & File & "'?" & vbCrLf & vbCrLf & "Note:" & vbCrLf & "Please always use the latest version for best results (bug fixes).", vbQuestion + vbYesNo, "Update Available")
                    If answer = vbYes Then
                        
                        Call NavigateToURL("http://adgtsecad1.ad.analog.com/ltxlimit/download/" & File)
                                              
                    End If
                
                End If
            
            End If
            
        Next File
    
    End If

ErrorHandler:

If Error <> "" And InStr(1, Error, "Automation error") = 0 Then
    MsgBox "You may manually open the link in the Home sheet if download fails.", vbCritical, "Download Failed!"
End If

End Function

Public Sub NavigateToURL(ByVal argURL As String)

  Const READYSTATE_COMPLETE As Integer = 4

  Dim objIE As Object
  
  Set objIE = CreateObject("InternetExplorer.Application")

  With objIE
    .Visible = False
    .Silent = True
    .navigate argURL
    Do Until .readyState = READYSTATE_COMPLETE
      DoEvents
    Loop
  End With

  objIE.Quit
  Set objIE = Nothing
  
End Sub

Public Function Autofill_Tnums(ByVal tnum As String) As String

    'Dim tnum_1st As String
    
    'Write decimals on test numbers A LA LTX datalog
    If TNUM_FILL = True Then
        If tnum <> "" Then TNUM_1ST = tnum
        If IsNumeric(TNUM_1ST) Then
            If Tnum_Subset = 0 Then
                    tnum = TNUM_1ST & ".00"
            ElseIf Len(CStr(Tnum_Subset)) = 3 Then
                'if e.g. subset is 0.1, add 0 to the end
                tnum = TNUM_1ST & Mid(CStr(Tnum_Subset), 2, 2) & "0"
            Else
                tnum = CStr(CDbl(TNUM_1ST) + Tnum_Subset)
            End If
        Else
            tnum = TNUM_1ST
        End If
        Tnum_Subset = Tnum_Subset + 0.01
    End If
    
    Autofill_Tnums = tnum

End Function

Public Function Autofill_Tnums_with_Ref(ByVal curr_line As Long, ByVal line_array As Variant) As String

    '1.0.2.1 - added auto fill tnums on parse with ref
    'On Error Resume Next

    'Dim tnum_1st As String
    Dim Line As Variant, comma As Integer, backslash As Integer, teststr As Integer, tnum As String
    Dim s As Integer, tnum_line As String, counter As Integer, x As Long, rem_cntr As Integer
    Dim hashtag As Integer, t As Integer
    
    counter = 0
    
    'search upward to get the tnums
    If TNUM_FILL = True Then
    
        For x = curr_line To LBound(line_array) Step -1
            Line = Trim(line_array(x))
            comma = InStr(1, Line, ",")
            backslash = InStr(1, Line, "\")
            teststr = InStr(1, Line, "TEST #")
            rem_cntr = InStr(1, Line, " REM ")
            
            '1.0.4.3
            If rem_cntr > 0 And rem_cntr < teststr And backslash = 0 Then GoTo NEXT_X
            
            If teststr > 0 Then
                tnum = "" 'clear everytime "TEST #" is found
'                If (comma > backslash) Or (comma = 0 And backslash > 0) Then
                    'Trim until the \ REM
'                    tnum_line = Mid(Line, 1, backslash)
'                    If (Strip(Getstring(tnum_line, "# "), True)) <> "" And teststr > 0 Then
'                        tnum = Strip(Getstring(tnum_line, "# "), True)
'                        'Tnum_Subset = 0
'                        'Rng.Offset(n, col_tnum).Value = tnum1
'                        GoTo JUMP
'                    End If
                If (comma > backslash And backslash <> 0) Or (comma = 0 And backslash > 0) Then
                    REM_Check (Line)
                    For s = 0 To UBound(VALID_STR)
                        If VALID_STR(s) <> "" Then
                        hashtag = InStr(1, VALID_STR(s), "TEST #")
                            If hashtag > 0 Then
                                tnum_line = Trim(Mid(VALID_STR(s), hashtag + 6, Len(VALID_STR(s)) - hashtag - 5))
                            End If
                            If IsNumeric(tnum_line) = True Then
                                tnum = tnum_line
                                'Tnum_Subset = 0
                                GoTo JUMP
                            Else
                                tnum = Validate_Tnum(tnum_line)
                                'Exit For
                                GoTo JUMP
                            End If
                        End If
                    Next s

                ElseIf comma = 0 And backslash = 0 Then
                    s = InStr(1, Line, "#")
                    tnum_line = Mid(Line, s + 1, Len(Line) - s)
                    tnum = Trim(tnum_line)
                    'Rng.Offset(n, col_tnum).Value = ""
                    GoTo JUMP
                ElseIf comma > 0 And backslash = 0 Then '1.0.9.9
                    s = InStr(1, Line, "#")
                    t = InStr(1, Line, """")
                    If t > 0 And t > s Then
                        'remove the test name
                        tnum_line = Mid(Line, s + 1, Len(Line) - (s + 1 + Len(Line) - t + 1))
                        If Mid(tnum_line, Len(tnum_line), 1) = "," Then tnum_line = Replace(tnum_line, ",", "")
                        tnum = Trim(tnum_line)
                        'Tnum_Subset = 0
                    End If
                    GoTo JUMP
                End If
JUMP:
                ' "+" character detected prior REM so probably tnum is a variable
                's = InStr(1, Line, "+")
                'If s > 0 And s < backslash Then
                '    tnum = ""
                '    TNUM_1ST = ""
                'End If
            
                If teststr > backslash And backslash <> 0 And tnum = "" Then
                    Call REM_Check(Line)
                    For s = 0 To UBound(VALID_STR)
                        If InStr(1, VALID_STR(s), "TEST #") > 0 Or InStr(1, VALID_STR(s), "TEST  #") > 0 Then
                            If InStr(1, VALID_STR(s), ",") > 0 Then VALID_STR(s) = Mid(VALID_STR(s), 1, InStr(1, VALID_STR(s), ",") - 1)
                            tnum = Trim(Mid(VALID_STR(s), InStr(1, VALID_STR(s), "#") + 1, Len(VALID_STR(s)) - (InStr(1, VALID_STR(s), "#"))))
                            TNUM_1ST = ""
                            'Tnum_Subset = 0 'still reset since a valid tnum is found although in a fmla
                            Exit For
                        End If
                    Next s
                End If
                Exit For
            End If
            'END OF TNUM
            'counter = counter + 1
            'If counter > 40 Then Exit For
NEXT_X:
        Next x
    
    'Write decimals on test numbers A LA LTX datalog
        If tnum <> TNUM_1ST Then Tnum_Subset = 0 ' reset if a different tnum is read
        If tnum <> "" Then TNUM_1ST = tnum
        If IsNumeric(TNUM_1ST) Then
            If Tnum_Subset = 0 Then
                    tnum = TNUM_1ST & ".00"
            ElseIf Len(CStr(Tnum_Subset)) = 3 Then
                tnum = TNUM_1ST & Mid(CStr(Tnum_Subset), 2, 2) & "0"
            Else
                tnum = CStr(CDbl(TNUM_1ST) + Tnum_Subset)
            End If
        Else
            tnum = TNUM_1ST
        End If
        Tnum_Subset = Tnum_Subset + 0.01
    End If
    
    Autofill_Tnums_with_Ref = tnum
    
    Erase line_array 'remove the contents of the variant array to save memory

End Function

Public Function Custom_Line_Filter(ByVal line_in As String, line_out As String)

    Dim filter_str1 As String, filter_str2 As String, filter_str3 As String
    
    If Cancel_Exec = True Then
        'LOG LOG LOG LOG
        tbox_output = vbCrLf & vbCrLf & "==============================" _
                             & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                             & vbCrLf & "==============================" & vbCrLf
        If CANCELED_Displayed = False Then
            Post parser_main.output_log, vbCrLf & tbox_output, False
            CANCELED_Displayed = True
        End If
        DoEvents
        Exit Function
        'END END END of LOG
    End If
    
    If CUST_LINE_FILT_EN = False Then
        line_out = line_in
        Exit Function
    End If
    
    Call Reduce_Spaces(line_in, line_in)
    
    filter_str1 = UCase(CStr(other_options.custom_line_filter1.value))
    filter_str2 = UCase(CStr(other_options.custom_line_filter2.value))
    filter_str3 = UCase(CStr(other_options.custom_line_filter3.value))
    
    line_out = "" 'ensure that it doesn't contain anything
    
    If filter_str1 <> "" And line_in <> "" Then
        If InStr(1, line_in, filter_str1) > 0 Then
            line_in = ""
        End If
    End If
    
    If filter_str2 <> "" And line_in <> "" Then
        If InStr(1, line_in, filter_str2) > 0 Then
            line_in = ""
        End If
    End If
    
    If filter_str3 <> "" And line_in <> "" Then
        If InStr(1, line_in, filter_str3) > 0 Then
            line_in = ""
        End If
    End If

    line_out = line_in

End Function

Public Function validate_options()

    Dim sel_var1_len As Integer, sel_var1_val_len As Integer, sel_var2_len As Integer, sel_var2_val_len As Integer, sel_var3_len As Integer, sel_var3_val_len As Integer
    Dim msg1 As String, msg2 As String, msg3 As String
    
    msg1 = "Please enter a valid variable in the 'Selector Variable' field, i.e. a letter. This variable is the one that sets which limits you want to be extracted. NOTE: LTX only uses CAPITAL letters."
    msg2 = "Please enter numbers 0 to 5 only in the 'Value' field. This number should correspond to the limits you want to be extracted."
    msg3 = "Variable entered is too long. LTX variables are usually very short, i.e. 'L', 'L1', L(1),..."
    
    If other_options.sel_var_auto.value = False Then
    
        sel_var1_len = Len(other_options.selector_var1.value)
        sel_var1_val_len = Len(other_options.selector_var1_val.value)
        
        sel_var2_len = Len(other_options.selector_var2.value)
        sel_var2_val_len = Len(other_options.selector_var2_val.value)
        
        sel_var3_len = Len(other_options.selector_var3.value)
        sel_var3_val_len = Len(other_options.selector_var3_val.value)
        
        If sel_var1_len > 0 And sel_var1_len <= 9 Then
            If IsNumeric(other_options.selector_var1.value) = True Then
                MsgBox msg1, vbInformation, "Invalid Entry"
                other_options.Show
            End If
        End If
        
        If sel_var2_len > 0 And sel_var2_len <= 9 Then
            If IsNumeric(other_options.selector_var2.value) = True Then
                MsgBox msg1, vbInformation, "Invalid Entry"
                other_options.Show
            End If
        End If
        
        If sel_var3_len > 0 And sel_var3_len <= 9 Then
            If IsNumeric(other_options.selector_var3.value) = True Then
                MsgBox msg1, vbInformation, "Invalid Entry"
                other_options.Show
            End If
        End If
        
        If sel_var1_len > 9 Then
            MsgBox msg3, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        If sel_var1_val_len > 2 Then
            MsgBox msg2, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        
        If sel_var2_len > 9 Then
            MsgBox msg3, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        If sel_var2_val_len > 2 Then
            MsgBox msg2, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        
        If sel_var3_len > 9 Then
            MsgBox msg3, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        If sel_var3_val_len > 2 Then
            MsgBox msg2, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        
        If sel_var1_len > 0 And sel_var1_len < 5 Then
            If sel_var1_val_len > 0 And sel_var1_val_len < 5 Then
                If IsNumeric(other_options.selector_var1_val.value) = False _
                    Or other_options.selector_var1_val.value < 0 Then
                    MsgBox msg2, vbInformation, "Invalid Value"
                    other_options.Show
                End If
            Else
                MsgBox "Please enter the value of the variable in the 'Value' field.", vbInformation, "Variable #1 Value Needed!"
                other_options.Show
            End If
        End If
        
        If sel_var2_len > 0 And sel_var2_len < 5 Then
            If sel_var2_val_len > 0 And sel_var2_val_len < 5 Then
                If IsNumeric(other_options.selector_var2_val.value) = False _
                    Or other_options.selector_var2_val.value < 0 Then
                    MsgBox msg2, vbInformation, "Invalid Value"
                    other_options.Show
                End If
            Else
                MsgBox "Please enter the value of the variable in the 'Value' field.", vbInformation, "Variable #2 Value Needed!"
                other_options.Show
            End If
        End If
        
        If sel_var3_len > 0 And sel_var3_len < 5 Then
            If sel_var3_val_len > 0 And sel_var3_val_len < 5 Then
                If IsNumeric(other_options.selector_var3_val.value) = False _
                    Or other_options.selector_var3_val.value < 0 Then
                    MsgBox msg2, vbInformation, "Invalid Value"
                    other_options.Show
                End If
            Else
                MsgBox "Please enter the value of the variable in the 'Value' field.", vbInformation, "Variable #3 Value Needed!"
                other_options.Show
            End If
        End If
        
        If sel_var1_val_len <> 0 And sel_var1_len = 0 Then
            MsgBox msg1, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        
        If sel_var2_val_len <> 0 And sel_var2_len = 0 Then
            MsgBox msg1, vbInformation, "Invalid Entry"
            other_options.Show
        End If
        
        If sel_var3_val_len <> 0 And sel_var3_len = 0 Then
            MsgBox msg1, vbInformation, "Invalid Entry"
            other_options.Show
        End If
    
    End If

End Function

'Find the common variable from limit line and its value which is used to select which limit set to use - 1.0.1.6
Function Detect_Lim_Selectors(ByVal lines As Variant)

    Dim x As Long, Line As Variant, var_found As Boolean, i As Integer, k As Integer, d As Integer
    Dim var2dlog As String, m As Integer, si As Integer, su As Integer, ti As Integer, tu As Integer
    Dim var(2) As String, string_arr() As String, e As Integer, var_index As Integer
    Dim key As String, t As Integer, s As Integer, var_value As String, Mode As Integer
    Dim j As Integer, p As Integer, q As Integer, w As Long, y As Integer, temp As String, temp_str As String
    
    On Error Resume Next
    
    var_found = False
    'var_value = ""
    var(0) = ""
    var(1) = ""
    var(2) = ""
    
    If SEL_VAR_AUTO_DET = True Then
        other_options.selector_var1.value = ""
        other_options.selector_var1_val.value = ""
        
        other_options.selector_var2.value = ""
        other_options.selector_var2_val.value = ""
        
        other_options.selector_var3.value = ""
        other_options.selector_var3_val.value = ""
    End If
    
    For x = 0 To UBound(lines)
        
        Line = Trim(lines(x))
        temp_str = Line
        Call Reduce_Spaces(temp_str, temp_str)
        Line = temp_str
        
        If Line <> "" Then
            
            If x < 1000 And var(0) = "" Then
                REM_Check (Line)
                '100   Z=4       \ REM 0=EHIO, 1=EWCR, 2=EFCR, 3=EQCR, 4=EQCT, 5=EQIT
                If InStr(1, Line, "=") > 0 And (InStr(1, Line, "EWCR") > 0 Or InStr(1, Line, "EFCR") > 0 Or InStr(1, Line, "EQCR") > 0 Or InStr(1, Line, "EQCT") > 0 Or InStr(1, Line, "QA") > 0 Or InStr(1, Line, "FT") > 0 Or InStr(1, Line, "GO SUB") > 0 Or InStr(1, Line, "GO  SUB") > 0) Then
                    For i = 0 To UBound(VALID_STR)
                        'get Z=4
                        d = InStr(1, VALID_STR(i), " ") '1.1.3.1 - changed from double space to single space since reduce_spaces was already called
                        t = InStr(1, VALID_STR(i), "=")
                        If t > 0 Then
                            var(0) = Trim(Mid(VALID_STR(i), d, t - d))
                            'get the value
                            'temp = Trim(Mid(VALID_STR(i), t + 1, Len(VALID_STR(i)) - t))
                        End If
                        'other_options.selector_var1_val.value = temp
                        If var(0) <> "" Then
                            If InStr(1, var(0), "IF ") = 1 Then
                                var(0) = Trim(Replace(var(0), "IF ", ""))
                            End If
                            Exit For
                        End If
                    Next i
                    
                    For i = 0 To UBound(VALID_STR)
                        If InStr(1, VALID_STR(i), " AND ") <> 0 And InStr(1, VALID_STR(i), " AND ") < InStr(1, VALID_STR(i), " SUB ") And InStr(1, VALID_STR(i), " AND ") < InStr(1, VALID_STR(i), " GO ") Then
                            d = InStr(1, VALID_STR(i), " AND ")
                            t = InStr(1, VALID_STR(i), "=")
                            t = InStr(t + 1, VALID_STR(i), "=")
                            temp = Trim(Mid(VALID_STR(i), d + 4, t - (d + 4)))
                            var(1) = temp
                            Exit For
                        End If 'there's another variable
                    Next i
                End If
                
                'find the variables' values, version 1.1.1.1
                other_options.selector_var1_val.value = "0"
                other_options.selector_var2_val.value = "0"
                For i = x To LBound(lines) Step -1
                    If var(0) <> "" Then
                        Line = Trim(lines(i))
                        REM_Check (Line)
                        For k = 0 To UBound(VALID_STR)
                            If InStr(1, VALID_STR(k), "IF ") = 0 And InStr(1, VALID_STR(k), var(0)) <> 0 Then
                                If InStr(1, VALID_STR(k), var(0) & "=") > 0 Then
                                    other_options.selector_var1_val.value = Trim(Mid(VALID_STR(k), InStr(1, VALID_STR(k), "=") + 1, Len(VALID_STR(k)) - InStr(1, VALID_STR(k), "=")))
                                    If IsNumeric(other_options.selector_var1_val.value) Then GoTo VAR1_VAL_FOUND
                                End If
                                'GoTo VAR1_VAL_FOUND
                                Exit For
                            End If
                        Next k
                    End If
                Next i
VAR1_VAL_FOUND:
                For i = x To LBound(lines) Step -1
                    If var(1) <> "" Then
                        Line = Trim(lines(i))
                        REM_Check (Line)
                        For k = 0 To UBound(VALID_STR)
                            If InStr(1, VALID_STR(k), "IF ") = 0 And InStr(1, VALID_STR(k), var(1)) <> 0 Then
                                If InStr(1, VALID_STR(k), var(1) & "=") > 0 Then
                                    other_options.selector_var2_val.value = Trim(Mid(VALID_STR(k), InStr(1, VALID_STR(k), "=") + 1, Len(VALID_STR(k)) - InStr(1, VALID_STR(k), "=")))
                                    If IsNumeric(other_options.selector_var2_val.value) Then GoTo VAR2_VAL_FOUND
                                End If
                                'GoTo VAR2_VAL_FOUND
                                Exit For
                            End If
                        Next k
                    End If
                Next i
VAR2_VAL_FOUND:
                
            End If
            
            'Find a dlog line
            Check_Line_If_Dlog (Line)
            If CURR_LINE_DLOG = True Then
            
                REM_Check (Line)
                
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
                
                If DLOG_LINE <> "" Then
                
                    'get the line number
                    string_arr = Split(Line)
                    
                    d = 0
                    string_arr = Split(Trim(DLOG_LINE))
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
                                'UNIT2DLOG = string_arr(i)
                                Exit For
                            End If
                        End If
                    Next i
                    
                    'Look up for around 10 lines above dlog line to find limit sets dependent on variables
                    If x > 20 Then 'avoid invalid argument method etc
                        For m = x - 1 To x - 11 Step -1
                            'Add other variable selectors 1.0.1.5
                            REM_Check (lines(m))
                            For k = 0 To UBound(VALID_STR)
                                e = InStr(1, VALID_STR(k), "=")
                                su = InStr(1, VALID_STR(k), " IF ")
                                tu = InStr(1, VALID_STR(k), " THEN ")
                                ti = InStr(1, VALID_STR(k), " " & var2dlog & ">") _
                                    + InStr(1, VALID_STR(k), " " & var2dlog & " >") _
                                    + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">") _
                                    + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & ">") _
                                    + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & ">") _
                                    + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & ">")
                                si = InStr(1, VALID_STR(k), " " & var2dlog & "<") _
                                    + InStr(1, VALID_STR(k), " " & var2dlog & " <") _
                                    + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") _
                                    + InStr(1, VALID_STR(k), "(" & var2dlog & " )" & "<") _
                                    + InStr(1, VALID_STR(k), "( " & var2dlog & ")" & "<") _
                                    + InStr(1, VALID_STR(k), "( " & var2dlog & " )" & "<")
                                Mode = InStr(1, VALID_STR(k), " MODE") 'do not save if mode, there's already a filter for this
                                If su < tu And (tu < ti Or tu < si) And su <> 0 And tu > 1 And e > 0 And Mode = 0 Then
                                    'Find atleast 2 occurences of the variable
                                    If var(0) = "" Then
                                        var(0) = Mid(VALID_STR(k), su + 4, Len(VALID_STR(k)) - (Len(VALID_STR(k)) - e + su + 4))
                                        
                                        'find the assigned value on var(0) ******************************************
                                        For w = 0 To UBound(lines)
                                            Line = Trim(lines(w))
                                            REM_Check (Line)
                                            var_value = ""
                                            For y = 0 To UBound(VALID_STR)
                                                key = " " + var(0) + "="
                                                t = InStr(1, VALID_STR(y), key)
                                                If t > 0 And InStr(1, VALID_STR(y), " IF ") = 0 And InStr(1, VALID_STR(y), " THEN ") = 0 And InStr(1, VALID_STR(y), " FOR ") = 0 And InStr(1, VALID_STR(y), " TO ") = 0 Then
                                                    'Line found
                                                     var_value = Mid(VALID_STR(y), t + Len(key), 1)
                                                     If var_value = " " Then 'there's a fucking space between "=" and the value
                                                        var_value = Trim(Mid(VALID_STR(k), t + Len(key), 3))
                                                     End If
                                                    If IsNumeric(var_value) Then
                                                        other_options.selector_var1_val.value = var_value
                                                    Else
                                                        other_options.selector_var1.value = ""
                                                    End If
                                                End If
                                            Next y 'next valid string
                                            If var_value <> "" Then Exit For
                                        Next w
                                        If var_value = "" Then var(0) = "" 'if loop done but no value found
                                        '#################### end of loop for finding var value #####################
                                        
                                    ElseIf var(1) = "" And var(0) <> "" Then
                                        var(1) = Mid(VALID_STR(k), su + 4, Len(VALID_STR(k)) - (Len(VALID_STR(k)) - e + su + 4))
                                        If var(1) = var(0) Then
                                            var(1) = ""
                                            Exit For 'look again
                                        Else 'look for the value
                                            'find the assigned value on var(0) ******************************************
                                            For w = 0 To UBound(lines)
                                                Line = Trim(lines(w))
                                                REM_Check (Line)
                                                var_value = ""
                                                For y = 0 To UBound(VALID_STR)
                                                    key = " " + var(1) + "="
                                                    t = InStr(1, VALID_STR(y), key)
                                                    If t > 0 And InStr(1, VALID_STR(y), " IF ") = 0 And InStr(1, VALID_STR(y), " THEN ") = 0 And InStr(1, VALID_STR(y), " FOR ") = 0 And InStr(1, VALID_STR(y), " TO ") = 0 Then
                                                        'Line found
                                                         var_value = Mid(VALID_STR(y), t + Len(key), 1)
                                                         If var_value = " " Then 'there's a fucking space between "=" and the value
                                                            var_value = Trim(Mid(VALID_STR(k), t + Len(key), 3))
                                                         End If
                                                        If IsNumeric(var_value) Then
                                                            other_options.selector_var2_val.value = var_value
                                                        Else
                                                            other_options.selector_var2.value = ""
                                                        End If
                                                    End If
                                                Next y 'next valid string
                                                If var_value <> "" Then Exit For
                                            Next w
                                            If var_value = "" Then var(1) = "" 'if loop done but no value found
                                            '#################### end of loop for finding var value #####################
                                        End If
                                        
                                    ElseIf var(2) = "" And var(1) <> "" And var(0) <> "" Then
                                        var(2) = Mid(VALID_STR(k), su + 4, Len(VALID_STR(k)) - (Len(VALID_STR(k)) - e + su + 4))
                                        If var(1) = var(0) Or var(2) = var(0) Or var(1) = var(2) Then
                                            var(2) = ""
                                            Exit For 'look again
                                        Else 'look for the value
                                            'find the assigned value on var(0) ******************************************
                                            For w = 0 To UBound(lines)
                                                Line = Trim(lines(w))
                                                REM_Check (Line)
                                                var_value = ""
                                                For y = 0 To UBound(VALID_STR)
                                                    key = " " + var(2) + "="
                                                    t = InStr(1, VALID_STR(y), key)
                                                    If t > 0 And InStr(1, VALID_STR(y), " IF ") = 0 And InStr(1, VALID_STR(y), " THEN ") = 0 And InStr(1, VALID_STR(y), " FOR ") = 0 And InStr(1, VALID_STR(y), " TO ") = 0 Then
                                                        'Line found
                                                         var_value = Mid(VALID_STR(y), t + Len(key), 1)
                                                         If var_value = " " Then 'there's a fucking space between "=" and the value
                                                            var_value = Trim(Mid(VALID_STR(k), t + Len(key), 3))
                                                         End If
                                                        If IsNumeric(var_value) Then
                                                            other_options.selector_var3_val.value = var_value
                                                        Else
                                                            other_options.selector_var3.value = ""
                                                        End If
                                                    End If
                                                Next y 'next valid string
                                                If var_value <> "" Then Exit For
                                            Next w
                                            If var_value = "" Then var(2) = "" 'if loop done but no value found
                                            '#################### end of loop for finding var value #####################
                                        End If

                                    End If
                                End If
                            Next k ' valid str
                        Next m '10 lines above dlog line
                    End If ' if x > 20 lines
                    
                End If 'if DLOG line is not empty
            
            End If 'if line is a dlog line
            
            '1.0.4.4
            REM_Check (lines(x))
            For p = 0 To UBound(VALID_STR)
                If InStr(1, VALID_STR(p), "=") > 0 And InStr(1, VALID_STR(p), " GO ") > 0 And InStr(1, VALID_STR(p), " SUB ") > 0 _
                    And (InStr(1, lines(x), "EWCR") > 0 Or InStr(1, lines(x), "EFCR") > 0 Or InStr(1, lines(x), "EQCR") > 0 _
                    Or InStr(1, lines(x), "EQCT") > 0 Or InStr(1, lines(x), "FT") Or InStr(1, lines(x), "QA")) Then
                    
                    'extract the letter
                    'IF Z=0 THEN GO SUB 35405 \ REM EWCR
                    j = InStr(1, VALID_STR(p), "IF ")
                    q = InStr(1, VALID_STR(p), "=")
                    If var(0) = "" Then
                        var(0) = Trim(Mid(VALID_STR(k), j + 2, q - (j + 2)))
                        
                        'find the assigned value on var(0) ******************************************
                        For w = 0 To UBound(lines)
                            Line = Trim(lines(w))
                            REM_Check (Line)
                            var_value = ""
                            For y = 0 To UBound(VALID_STR)
                                key = " " + var(0) + "="
                                t = InStr(1, VALID_STR(y), key)
                                If t > 0 And InStr(1, VALID_STR(y), " IF ") = 0 And InStr(1, VALID_STR(y), " THEN ") = 0 And InStr(1, VALID_STR(y), " FOR ") = 0 And InStr(1, VALID_STR(y), " TO ") = 0 Then
                                    'Line found
                                     var_value = Mid(VALID_STR(y), t + Len(key), 1)
                                     If var_value = " " Then 'there's a fucking space between "=" and the value
                                        var_value = Trim(Mid(VALID_STR(k), t + Len(key), 3))
                                     End If
                                    If IsNumeric(var_value) Then
                                        other_options.selector_var1_val.value = var_value
                                    Else
                                        other_options.selector_var1.value = ""
                                    End If
                                End If
                            Next y 'next valid string
                            If var_value <> "" Then Exit For
                        Next w
                        If var_value = "" Then var(0) = "" 'if loop done but no value found
                        '#################### end of loop for finding var value #####################
                    End If
                End If
            Next p
            
        End If 'if Line is not empty
        
        If var(0) <> "" Then
            other_options.selector_var1.value = var(0)
        End If
        
        If var(1) <> "" Then
            other_options.selector_var2.value = var(1)
        End If
        
        If var(2) <> "" Then
            other_options.selector_var3.value = var(2)
        End If
        
        If var(0) <> "" And var(1) <> "" And var(2) <> "" Then var_found = True
        If var_found = True Then Exit For
        DoEvents
    
    Next x
    
    DLOG_LINE = "" 'clear as this was only used for searching
    
    If Not IsNumeric(other_options.selector_var1_val.value) Then
        other_options.selector_var1.value = ""
    End If
    If Not IsNumeric(other_options.selector_var2_val.value) Then
        other_options.selector_var2.value = ""
    End If
    If Not IsNumeric(other_options.selector_var3_val.value) Then
        other_options.selector_var3.value = ""
    End If
    VAR_S(0) = UCase(other_options.selector_var1.value)
    VAR_S(1) = UCase(other_options.selector_var2.value)
    VAR_S(2) = UCase(other_options.selector_var3.value)
    
    VAR_S_VAL(0) = other_options.selector_var1_val.value
    VAR_S_VAL(1) = other_options.selector_var2_val.value
    VAR_S_VAL(2) = other_options.selector_var3_val.value
    
    Erase lines 'remove the contents of the variant array to save memory

End Function

'1.0.2.6 - check if the txt file is really an LTX program
Public Function Check_If_LTX_Program(ByVal lines As Variant) As Boolean

    Dim s As Integer, t As Integer, u As Integer, v As Integer
    Dim i As Integer, Line As Variant, s_cntr As Long, t_cntr As Long, u_cntr As Long, v_cntr As Long
    
    s_cntr = 0
    t_cntr = 0
    u_cntr = 0
    v_cntr = 0
    
    For i = LBound(lines) To UBound(lines)
        
        Line = Trim(lines(i))
        s = InStr(1, Line, " DLOG ")
        t = InStr(1, Line, " FAIL")
        u = InStr(1, Line, " TEST #")
        v = InStr(1, Line, " REM ")
        
        If s > 0 Then s_cntr = s_cntr + 1
        If t > 0 Then t_cntr = t_cntr + 1
        If u > 0 Then u_cntr = u_cntr + 1
        If v > 0 Then v_cntr = v_cntr + 1
    
    Next i
    
    If s_cntr <> 0 And t_cntr <> 0 And u_cntr <> 0 And v_cntr <> 0 Then
        Check_If_LTX_Program = True
    Else
        Check_If_LTX_Program = False
    End If
    
    Erase lines 'remove the contents of the variant array to save memory

End Function

Public Function Limits_Counter(ByVal ll As String, ByVal ul As String)

    If IsNumeric(ll) = True And ll <> "" Then
        TOTAL_LIMITS = TOTAL_LIMITS + 1
    End If
    
    If IsNumeric(ul) = True And ul <> "" Then
        TOTAL_LIMITS = TOTAL_LIMITS + 1
    End If

End Function

Function IsValidFileName(sFileName As String) As Boolean
    Dim lstIllegal As Variant
    Dim i As Long
    Dim result As Boolean
    
    lstIllegal = Array("/", "\", ":", "*", "?", "&lt; ", ">", "|", """")
    result = True
    
    For i = LBound(lstIllegal) To UBound(lstIllegal)
        If InStr(1, sFileName, lstIllegal(i)) > 0 Then
            result = False
            Exit Function
        End If
    Next i
    IsValidFileName = result
End Function
