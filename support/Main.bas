Attribute VB_Name = "Main"
Option Explicit

Public APP_VERSION As String
Public EXPIRED As Boolean
Public Lim_Vars() As Variant
Public Lim_Vars2() As Variant
Public array_elements As Integer
Public DLOG_LINE_ARR() As String
Public lim_line_arr() As String
Public LIM_LINE_ARR2() As Variant
Public CONTAINS_TNUM As Boolean
Public Comments As String
Public COMMENTS_UL As String
Public COMMENTS_LL As String
Public FIND_VAR_LIMS_MATCH As Boolean
Public VALID_STR() As String
Public LIM_VARS_INDEX As Integer
Public Nth As Integer
Public PREV_FOLDER As String
Public FILTERED_TNUMS() As String
Public DEBUG_RUN As Boolean
Public SEARCH_DIRECTION As String
Public TNUM_FILL As Boolean
Public PREV_TNUM As String
Public PREV_DLOG_LINE As String
Public PREV_LINE_NUM As String

'Don't go over 50,000 (Hidden vbCrLf's count as 2 characters)
Const MAXCHARS = 50000

Public tbox_output As String
Public PREV_LEN As Long
Public Cancel_Exec As Boolean

Public MODE_FLAG As Boolean
Public LIM_IS_VAR_FLAG As Boolean
Public PREV_LINE_DLOG As Boolean
Public PREV_LINE_LIMS As Boolean
Public CURR_LINE_DLOG As Boolean
Public CURR_LINE_LIMS As Boolean
Public CURR_FAIL_FLAG As Boolean
Public PREV_FAIL_FLAG As Boolean
Public CURR_IF_FLAG As Boolean
Public PREV_IF_FLAG As Boolean

Public CURR_GOTO_FLAG As Boolean
Public PREV_GOTO_FLAG As Boolean
Public CURR_THEN_FLAG As Boolean
Public PREV_THEN_FLAG As Boolean
Public COMMENT_FLAG As Boolean
Public DLOG_LINE As String
Public LIM_LINE As String
Public DLOG_INDEX As Integer
Public LIM_INDEX As Integer
Public line_num As Long
Public tnum As Variant

Public INCLD_LINENUM As Boolean
Public SEARCH_ALL As Boolean
Public SEARCH_UP As Boolean
Public SEARCH_DOWN As Boolean
Public STOP_WHEN_FOUND As Boolean

Public UTL As String
Public LTL As String
Public UTL_Val As String
Public LTL_Val As String
Public UTL_unit As String
Public LTL_unit As String

Public UTL_Val1 As String
Public LTL_Val1 As String
Public UTL_unit1 As String
Public LTL_unit1 As String

Public UTL_note As String
Public LTL_note As String
Public UTL_note1 As String
Public LTL_note1 As String
Public EQ_SUB_UL As String
Public EQ_SUB_LL As String
Public lim_var As String
Public LIM_VAR2 As String
Public DLOG_LINE4CHECK As String
Public LIM_LINE4CHECK  As String
Public VAR2DLOG_COMMENT As String
Public NEXT_LINE_DLOG As Boolean
Public TNAME_COMMENT As String
Public LIM_LINE_COMM As String
Public DLOG_LINE_COMM As String
Public total_dlog_counter As Long
Public LIM_LINE_MATCH As Boolean
Public LIM_LINE_MATCH_DLOG As Boolean
Public UNIT2DLOG As String
Public SUB_MATCH_UNITS As Boolean
Public SUB_LINES As Variant
Public SUB_LINES_INDEX As Integer
Public SUB_FOUND As Boolean

Public TNUM_1ST As String
Public Tnum_Subset As Double
Public UL_PREV_INDEX As Long
Public LL_PREV_INDEX As Long
Public SEL_VAR_AUTO_DET As Boolean
Public PREV_DIRECTION As String
Public TOTAL_LIMITS As Long


Public CANCELED_Displayed As Boolean
Public DLOG_LIM_FILE_Clicked As Boolean

Public MODE1_0 As Boolean, MODE1_1 As Boolean, MODE1_2 As Boolean, MODE1_3 As Boolean, MODE1_4 As Boolean, MODE1_5 As Boolean, MODE1_6 As Boolean, MODE1_ALL As Boolean
Public MODE2_0 As Boolean, MODE2_1 As Boolean, MODE2_2 As Boolean, MODE2_3 As Boolean, MODE2_4 As Boolean, MODE2_5 As Boolean, MODE2_6 As Boolean, MODE2_ALL As Boolean
Public MODE3_0 As Boolean, MODE3_1 As Boolean, MODE3_2 As Boolean, MODE3_3 As Boolean, MODE3_4 As Boolean, MODE3_5 As Boolean, MODE3_6 As Boolean, MODE3_ALL As Boolean
Public MODE4_0 As Boolean, MODE4_1 As Boolean, MODE4_2 As Boolean, MODE4_3 As Boolean, MODE4_4 As Boolean, MODE4_5 As Boolean, MODE4_6 As Boolean, MODE4_ALL As Boolean
Public Mode1 As String, Mode2 As String, Mode3 As String, Mode4 As String

'launches the main window when invoked via the excel button
Sub launch_parser_window()

Call Init_UserForm
Call read_prev_dir
'Call check_for_newer_version 'moved to workbook onload
parser_main.Show

End Sub


Sub ParseFiles()
    
    Dim Data()  As Byte
    Dim File    As Variant
    Dim Files   As Variant
    Dim Folder  As Object
    Dim Line    As Variant
    Dim lines   As Variant
    'Dim lines1   As Variant
    Dim key     As Variant
    Dim key1     As Variant
    Dim key2     As Variant
    
    Dim Keys    As Variant
    'Dim mode_keys    As Variant
    Dim n       As Long
    Dim path    As Variant
    Dim rng     As range
    Dim s       As Long
    Dim t       As Long
    Dim Text    As String
    'Dim Text1 As String
    Dim Wks     As Worksheet
    Dim x       As Long
    Dim y       As Long
    Dim o       As Long
    Dim x_i      As Long
    Dim h       As Integer
    Dim i       As Integer
    Dim j       As Integer
    'Dim k       As Integer
    Dim file_cnt       As Integer
    Dim teststr As Integer
    Dim comma As Integer
    Dim backslash As Integer
    
    Dim xkey     As Variant
    Dim prev_line  As Variant
    Dim Exclude_keys As Variant
    Dim exclude As Long
    Dim x_count As Long
    Dim m       As Long
    
    Dim lim_var As String
    Dim COMMENTS_UTL As String
    Dim COMMENTS_LTL As String
    
    'offsets only not actual address
    Dim col_strlin
    Dim col_tname As Integer
    Dim col_llunit As Integer
    Dim col_ulunit As Integer
    Dim col_ll As Integer
    Dim col_ul As Integer
    Dim col_ll_val As Integer
    Dim col_ul_val As Integer
    Dim col_ll_vars As Integer, col_ul_vars As Integer
    Dim col_tnum As Integer
    Dim col_unit As Integer
    Dim col_comms As Integer
    Dim col_linenum As Integer
    Dim cell_add As String
    'Dim TNUM As Variant
    Dim tnum_line As String
    Dim ws As Variant
    Dim test_unit As Variant
    Dim cell_add_focus As String
    
    Dim StartTime As Date
    Dim EndTime As Date
    Dim Elapsed As Double
    Dim TimeRemaining As Double

    Dim linenum As String
    Dim DLOG As String
    
    Dim cmt As comment
    Dim str_len As Integer, line_len As Integer
    
    Dim total_line_count As Long
    Dim line_counter As Long
    Dim percent_complete As Double
    
    Dim hours As Integer
    Dim minutes As Integer
    Dim seconds As Integer
    Dim rem_time As Variant
    
    Dim g As Integer
    
    Call Check_Trial_Period
    
    Cancel_Exec = False
    
    'Remember time when macro starts
    StartTime = Now
    
    'FIND_VAR_LIMS_MATCH = True
'    INCLD_LINENUM = False
'    SEARCH_ALL = True
'    SEARCH_UP = False
'    SEARCH_DOWN = False

     If parser_main.search_all_option.value = True Then SEARCH_ALL = True Else SEARCH_ALL = False
     If parser_main.search_down_option.value = True Then SEARCH_DOWN = True Else SEARCH_DOWN = False
     If parser_main.search_up_option.value = True Then SEARCH_UP = True Else SEARCH_UP = False
     If parser_main.include_line_num.value = True Then INCLD_LINENUM = True Else INCLD_LINENUM = False
     If parser_main.stop_at_find.value = True Then STOP_WHEN_FOUND = True Else STOP_WHEN_FOUND = False
     If parser_main.match_units.value = True Then SUB_MATCH_UNITS = True Else SUB_MATCH_UNITS = False
     
     If SEARCH_ALL = True Then
        SEARCH_DIRECTION = "Full"
     ElseIf SEARCH_DOWN = True Then
        SEARCH_DIRECTION = "Down"
     ElseIf SEARCH_UP = True Then
        SEARCH_DIRECTION = "Up"
     End If
     
     If parser_main.stop_at_find.value = False Then
        SUB_MATCH_UNITS = False 'disable even if it checked
     End If
     
    If parser_main.mode1_select.value = 0 Then MODE1_0 = True Else MODE1_0 = False
    If parser_main.mode1_select.value = 1 Then MODE1_1 = True Else MODE1_1 = False
    If parser_main.mode1_select.value = 2 Then MODE1_2 = True Else MODE1_2 = False
    If parser_main.mode1_select.value = 3 Then MODE1_3 = True Else MODE1_3 = False
    If parser_main.mode1_select.value = 4 Then MODE1_4 = True Else MODE1_4 = False
    If parser_main.mode1_select.value = 5 Then MODE1_5 = True Else MODE1_5 = False
    If parser_main.mode1_select.value = "ALL" Then MODE1_ALL = True Else MODE1_ALL = False
    
    If parser_main.mode2_select.value = 0 Then MODE2_0 = True Else MODE2_0 = False
    If parser_main.mode2_select.value = 1 Then MODE2_1 = True Else MODE2_1 = False
    If parser_main.mode2_select.value = 2 Then MODE2_2 = True Else MODE2_2 = False
    If parser_main.mode2_select.value = 3 Then MODE2_3 = True Else MODE2_3 = False
    If parser_main.mode2_select.value = 4 Then MODE2_4 = True Else MODE2_4 = False
    If parser_main.mode2_select.value = 5 Then MODE2_5 = True Else MODE2_5 = False
    If parser_main.mode2_select.value = "ALL" Then MODE2_ALL = True Else MODE2_ALL = False
    
    If parser_main.mode3_select.value = 0 Then MODE3_0 = True Else MODE3_0 = False
    If parser_main.mode3_select.value = 1 Then MODE3_1 = True Else MODE3_1 = False
    If parser_main.mode3_select.value = 2 Then MODE3_2 = True Else MODE3_2 = False
    If parser_main.mode3_select.value = 3 Then MODE3_3 = True Else MODE3_3 = False
    If parser_main.mode3_select.value = 4 Then MODE3_4 = True Else MODE3_4 = False
    If parser_main.mode3_select.value = 5 Then MODE3_5 = True Else MODE3_5 = False
    If parser_main.mode3_select.value = "ALL" Then MODE3_ALL = True Else MODE3_ALL = False
    
    If parser_main.mode4_select.value = 0 Then MODE4_0 = True Else MODE4_0 = False
    If parser_main.mode4_select.value = 1 Then MODE4_1 = True Else MODE4_1 = False
    If parser_main.mode4_select.value = 2 Then MODE4_2 = True Else MODE4_2 = False
    If parser_main.mode4_select.value = 3 Then MODE4_3 = True Else MODE4_3 = False
    If parser_main.mode4_select.value = 4 Then MODE4_4 = True Else MODE4_4 = False
    If parser_main.mode4_select.value = 5 Then MODE4_5 = True Else MODE4_5 = False
    If parser_main.mode4_select.value = "ALL" Then MODE4_ALL = True Else MODE4_ALL = False
     
    Nth = parser_main.Nth.value
     
    cell_add = "A2"
    'col_strlin = 0
    col_linenum = 0
    col_tnum = 1
    col_tname = 2
    'col_llunit = 3
    'col_ulunit = 4
    col_ll_val = 3
    col_ul_val = 4
    col_unit = 5
    If FIND_VAR_LIMS_MATCH = True Then
        col_ll = 6 '4
        col_ul = 7 '5
        col_comms = 10 '6
        col_ll_vars = 8
        col_ul_vars = 9
    Else
        col_ll = 6 '4
        col_ul = 7 '5
        col_comms = 8 '6
        col_ll_vars = 9
        col_ul_vars = 10
    End If
    'col_unit = 5 '6
    
    total_line_count = 0
    line_counter = 0
    parser_main.output_log.Text = ""
    
        'Strings to search for in the text.
        'Keys = Array("<", ">", "DLOG")
        'Keys = Array("MODE", "THEN FAIL", "THEN  FAIL", "DLOG", "TEST #")
        'Exclude_keys = Array("    REM")
        
        ' Select Folder path of the text files to be parsed.
'        With Application.FileDialog(msoFileDialogFolderPicker)
'            .AllowMultiSelect = False
'            .Show
'            If .SelectedItems.Count > 0 Then
'                Path = .SelectedItems(1)
'            Else
'                Exit Sub
'            End If
'        End With
        
        ' To use a fixed folder path, delete the With ... End With lines above.
        ' Remove the comment (single quote) from the line below. Change the path to your files.
         path = parser_main.dir_input
        
'        Set Wks = ActiveSheet
'        Set Rng = Wks.Range("C10")
'
'        ' Clear any previous parsed text.
'        Intersect(Rng.CurrentRegion, Rng.CurrentRegion.Offset(1, 0)).ClearContents
        
            ' Open the folder using it's path.
            With CreateObject("Shell.Application")
                Set Folder = .Namespace(path)
            End With
        
            ' Check that the folder exists.
            If Folder Is Nothing Then
                MsgBox path & "Directory not found. Please select a valid directory where your LTX programs are located.", vbExclamation, "Directory ERROR"
                Exit Sub
            End If
        
            ' Return all files, links, and folders in the folder.
            Set Files = Folder.Items
        
            ' Filter out only text files.
            Files.Filter 64, "*.txt;*.00;*.01;*.02;*.03;*.04;*.05;*.06;*.07;*.08;*.09;*.10;*.11;*.12;*.13;*.14;*.15" ';*.pm"
                
                ' Step through each text file in the folder.
                
                'LOG LOG LOG LOG
                o = 0
                For Each File In Files
                    o = o + 1
                    file_cnt = o
                    Open File.path For Binary Access Read As #1
                        ReDim Data(LOF(1))
                        Get #1, , Data
                    Close #1
                    ' Convert the byte array to a text string.
                    Text = StrConv(Data, vbUnicode)
                    ' Divide the text into individual lines using the carriage return and line feed characters.
                    lines = Split(Text, vbCrLf)
                    total_line_count = total_line_count + UBound(lines) + 1
                Next File
                DoEvents
                    
                tbox_output = "Found a total of " & o & " file(s)."
                Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
                ' END END END of LOG
                
                o = 0
                For Each File In Files
                    
                    total_dlog_counter = 0
                    LIM_INDEX = 0
                    DLOG_INDEX = 0
                    LIM_LINE = ""
                    DLOG_LINE = ""
                    LIM_LINE4CHECK = ""
                    DLOG_LINE4CHECK = ""
                    VAR2DLOG_COMMENT = ""
                    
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
                        Exit Sub
                        'END END END of LOG
                    End If
                    
                    'LOG LOG LOG LOG
                    tbox_output = "Parsing file '" & File & "', (" & o + 1 & " of " & file_cnt & ")."
                    Post parser_main.output_log, vbCrLf & tbox_output, False
                    o = o + 1
                    DoEvents
                    'END END END of LOG
                    
                    'delete any existing sheet for overwrite
                    deletedatasheet (File)
                    
                    'Create a new sheet for writing
                    With ThisWorkbook
                        Set ws = .Sheets.Add(after:=.Sheets(.Sheets.count))
                        ws.Name = File
                    End With
                    
                    Set ws = ActiveSheet
                    Set rng = ws.range(cell_add)
                    
                    'Write column headers (Tname, LL, UL, Unit)
                    rng.offset(-1, 0).value = "Line #"
                    rng.offset(-1, 1).value = "Tnum"
                    rng.offset(-1, 2).value = "Test Name"
                    rng.offset(-1, 3).value = "Lower Limit"
                    rng.offset(-1, 4).value = "Upper Limit"
                    rng.offset(-1, 5).value = "Units"
                    rng.offset(-1, 6).value = "LL Extracted"
                    rng.offset(-1, 7).value = "UL Extracted"
                    
                    If FIND_VAR_LIMS_MATCH = True Then
                        rng.offset(-1, 10).value = "Remarks"
                        rng.offset(-1, 8).value = "LL Variable Instances"
                        rng.offset(-1, 9).value = "UL Variables Instances"
                    Else
                        rng.offset(-1, 8).value = "Remarks"
                    End If
                    
                    range(cell_add).offset(-1, 0).EntireRow.Font.Bold = True
                    
                    'Clear any previous parsed text.
                    'Intersect(Rng.CurrentRegion, Rng.CurrentRegion.Offset(1, 0)).ClearContents
                
                   ' Read all of the text into a byte array.
                    Open File.path For Binary Access Read As #1
                        ReDim Data(LOF(1))
                        Get #1, , Data
                    Close #1
                    
                    ' Convert the byte array to a text string.
                    Text = StrConv(Data, vbUnicode)
                    
                    ' Divide the text into individual lines using the carriage return and line feed characters.
                    lines = Split(Text, vbCrLf)
                    
                    '*******************************************
                    'EXTRACT LIMITS THAT ARE ASSIGNED WITH VARIABLES AND PUT THEM ALL IN A SHEET FOR LOOK UP LATER
                    ' Extract_Lim_Vars (Lines)
                    '*******************************************
                    
                    
                    'LOG LOG LOG LOG
                    'tbox_output = "Parsing " & UBound(lines) + 1 & " lines of '" & File & "'."
                    'Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
                    'DoEvents
                    'END END END of LOG
                    
                    ' Step through each line of text.
                    For x = 0 To UBound(lines)
                        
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
                            Exit Sub
                            'END END END of LOG
                        End If
                        
                        'LOG LOG LOG LOG
                        tbox_output = "Processing line (" & x + 1 & ") of " & UBound(lines) + 1
                        Post parser_main.output_log, vbCrLf & tbox_output, True
                        If x = UBound(lines) Then
                            Post parser_main.output_log, ". - Done. " & vbCrLf, False
                            tbox_output = "Found a total of " & total_dlog_counter & " test parameters and " & TOTAL_LIMITS & " limits."
                            Post parser_main.output_log, tbox_output & vbCrLf, True
                        End If
                        DoEvents
                        'END END END of LOG
                    
                        ' Remove any leading or trailing spaces.
                        Line = Trim(lines(x))
                        
                        'x_count = 0
                        
                        ' Search the line if it is not blank.
                        If Line <> "" Then
                        
                        'Check_Line_If_Comment (Line)
                        
                        'Check line if there are valid STRINGs else skip this line
                        REM_Check (Line)
                        s = 0
                        For i = 0 To UBound(VALID_STR)
                            If VALID_STR(i) <> "" Then
                                s = s + 1
                            End If
                            If s <> 0 Then
                                COMMENT_FLAG = False
                            Else
                                COMMENT_FLAG = True
                            End If
                            
                        Next i
                        
                        'check if next line is still a DLOG line and has 'MODE'
                        If x < UBound(lines) Then
                            REM_Check (lines(x + 1))
                            s = 0
                            y = 0
                            For i = 0 To UBound(VALID_STR)
                                s = InStr(1, VALID_STR(i), "DLOG ")
                                t = InStr(1, VALID_STR(i), "REMDLOG") + InStr(1, VALID_STR(i), "REMIF")
                                g = InStr(1, VALID_STR(i), " MODE")
                                If s > 0 And t = 0 And g > 0 Then
                                    y = y + 1
                                End If
                                If y <> 0 Then
                                    NEXT_LINE_DLOG = True
                                Else
                                    NEXT_LINE_DLOG = False
                                End If
                            Next i
                        End If
                        
                        If COMMENT_FLAG = False Then
                                               
                            'remove any lines containing exclude keys
                            'For Each xkey In Exclude_keys
                            '    exclude = InStr(1, Line, xkey)
                            '    x_count = x_count + exclude
                            'Next xkey
                                                                               
                            'If x_count = 0 Then
                                
                                'Check line for "MODE", "IF", "THEN" & "GOTO"
                                Check_Line_If_Conditional (Line)
                                                               
                                'Search line for "DLOG"
                                Check_Line_If_Dlog (Line)
                                linenum = line_num
                                
                                If CURR_LINE_DLOG = False And Line <> "" Then 'DLOG string not found, so this could be the limits line
                                    
                                    key1 = "THEN FAIL"
                                    key2 = "THEN  FAIL"
                                    s = InStr(1, Line, key1) + InStr(1, Line, key2)
                                    If s > 0 And MODE_FLAG = False Then 'single limit line
                                        LIM_LINE4CHECK = Line ' for checking of limit and dlog lines matching
                                        LIM_LINE = Line
                                        LIM_INDEX = 0 ' reset if not conditional limits
                                        CURR_LINE_LIMS = True
                                    ElseIf s > 0 And MODE_FLAG = True Then 'conditional limits
                                        ReDim Preserve lim_line_arr(LIM_INDEX)
                                        lim_line_arr(LIM_INDEX) = Line
                                        LIM_LINE4CHECK = ""
                                        LIM_INDEX = LIM_INDEX + 1
                                        
'                                        'MODEx maxes out at 5 indexes
'                                        If LIM_INDEX > 6 Then 'reset!
'                                            'Clear array contents after being written
'                                            For i = 0 To UBound(LIM_LINE_ARR)
'                                                LIM_LINE_ARR(i) = ""
'                                            Next i
'                                            LIM_INDEX = 0 ' start again at 0
'                                            LIM_LINE_ARR(LIM_INDEX) = Line ' re-assign
'                                            LIM_LINE4CHECK = ""
'                                            LIM_INDEX = LIM_INDEX + 1
'                                        End If
                                        
                                        CURR_LINE_LIMS = True
                                    Else
                                        CURR_LINE_LIMS = False
                                    End If
                                End If
                                
'                                tnum0 = Get_Tnum(Line)
'                                If tnum0 <> "" And CONTAINS_TNUM = True And CURR_LINE_DLOG = False Then
'                                    tnum1 = tnum0
'                                    Rng.Offset(n, col_tnum).Value = tnum1
'                                End If

                                'get tnum from each line if present
                                'save until datalogging
                                comma = InStr(1, Line, ",")
                                backslash = InStr(1, Line, "\")
                                teststr = InStr(1, Line, "TEST #")
                                If teststr > 0 Then
                                    tnum = "" 'clear everytime "TEST #" is found
                                    If (comma > backslash) Or (comma = 0 And backslash > 0) Then
                                        'Trim until the \ REM
                                        tnum_line = Mid(Line, 1, backslash)
                                        If (Strip(Getstring(tnum_line, "# "), True)) <> "" And teststr > 0 Then
                                            tnum = Strip(Getstring(tnum_line, "# "), True)
                                            'Rng.Offset(n, col_tnum).Value = tnum1
                                        End If
                                    ElseIf comma = 0 And backslash = 0 Then
                                        s = InStr(1, Line, "#")
                                        tnum_line = Mid(Line, s + 1, Len(Line) - s)
                                        tnum = Trim(tnum_line)
                                        'Rng.Offset(n, col_tnum).Value = ""
                                    End If
                                    ' "+" character detected prior REM so probably tnum is a variable
                                    s = InStr(1, Line, "+")
                                    If s > 0 And s < backslash Then
                                        tnum = ""
                                    End If
                                End If
                                
                                'Look for FAIL key only
                                key1 = "FAIL"
                                line_len = Len(Line) ' line length
                                s = InStr(1, Line, key1)
                                If s > 0 And InStr(1, Line, " THEN ") = 0 And InStr(1, Line, " IF ") = 0 Then
                                    str_len = s + Len(key1) - 1 'line length if FAIL has no succeeding texts
                                    CURR_FAIL_FLAG = True
                                Else
                                    CURR_FAIL_FLAG = False
                                End If
                                
                                'If str_len = line_len And CURR_LINE_DLOG = False And (InStr(1, prev_line, ">") > 0 Or InStr(1, prev_line, "<") > 0) And dlog > 0 Then
                                If CURR_FAIL_FLAG = True And CURR_LINE_DLOG = False And (InStr(1, prev_line, ">") > 0 Or InStr(1, prev_line, "<") > 0) Then
                                    x_i = x
                                    i = 0
                                    h = 0
                                    'search 19 lines up
                                    While i < 19 'And (InStr(1, prev_line, ">") > 0 Or InStr(1, prev_line, "<") > 0)
                                        Line = Trim(lines(x_i))
                                        
                                        'Detect if the entire line is commented out
                                        'Do not bother if the line is a comment to save time
                                        s = InStr(1, Line, " REM")
                                        t = InStr(1, Line, "\")
                                        
                                        If s > 0 And t = 0 And s < 13 Then ' 13 chars after REM
                                            COMMENT_FLAG = True
                                        Else
                                            COMMENT_FLAG = False
                                        End If
                                        
                                        If COMMENT_FLAG = False Then
                                        
                                            s = InStr(1, Line, "MODE")
                                            t = InStr(1, Line, "GO TO")
                                            If s > 0 And t > 0 Then
                                                ReDim Preserve lim_line_arr(h)
                                                lim_line_arr(h) = Line
                                                h = h + 1
                                            End If
                                            
                                        End If 'COMMENT FLAG
                                        
                                        If i > 2 And s = 0 And t = 0 Then
                                            i = 999 'exit loop search strings can longer be found
                                        End If
                                    i = i + 1
                                    x_i = x_i - 1 'reverse
                                    Wend
                                End If
                                
                                'Remove all modes not selected before doing anything else
                                Call Mode_Filter(DLOG_LINE, DLOG_LINE)
                                
                                'Trim down dlog / Capture string inside ""
                                If DLOG_LINE <> "" Then
                                    DLOG_LINE4CHECK = DLOG_LINE
                                    DLOG_LINE_COMM = DLOG_LINE
                                    DLOG_LINE = Getstring(DLOG_LINE, """")
                                End If
                                
                                If line_num = "32000" Then
                                    Debug.Print ("")
                                End If
                                
                                If DLOG_LINE4CHECK <> "" And LIM_LINE4CHECK <> "" Then
                                    If DLOG_MATCH_LIM(DLOG_LINE4CHECK, LIM_LINE4CHECK) = False Then
                                        LIM_LINE = ""
                                        UTL = ""
                                        LTL = ""
                                    Else
                                        LIM_LINE = LIM_LINE4CHECK
                                        LIM_INDEX = 0 'ensure that the limits are not inside an array
                                    End If
                                End If
                                                               
                                'Limit line not blank and not conditional limit
                                If LIM_LINE <> "" And LIM_INDEX = 0 Then
                                    
                                    UTL = Trim(Getstring(LIM_LINE, ">"))
                                    LTL = Trim(Getstring(LIM_LINE, "<"))
                                    
                                    If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                         
                                        Call Search_Limits_Vars(UTL, lines, x, True, False)
                                        Call Search_Limits_Vars(LTL, lines, x, False, True)
                                        
                                    End If 'search for variable limits
                                    
                                    'COMMENTS = "Limits found."
                                'Might be conditional limits
                                ElseIf PREV_LINE_DLOG = False And PREV_LINE_LIMS = False And CURR_LINE_DLOG = True Then
                                    UTL = ""
                                    LTL = ""
                                    Comments = "No limits found. Possible that the limits are conditional."
                                ElseIf PREV_LINE_DLOG = True And CURR_LINE_DLOG = True And CURR_IF_FLAG = False And CURR_THEN_FLAG = False Then
                                    UTL = ""
                                    LTL = ""
                                    Comments = "No limits found. You may want to verify in the program."
                                'End If
                                ElseIf PREV_LINE_DLOG = True And CURR_LINE_DLOG = True And CURR_IF_FLAG = True And CURR_THEN_FLAG = True Then
                                    UTL = ""
                                    LTL = ""
                                    Comments = "Datalogging seems conditional and probably uses the previous parameter's limit(s)."
                                ElseIf DLOG_LINE <> "" And LIM_LINE = "" Then
                                    Comments = "No limits found."
                                End If
                                
                                
'                                If LINE_NUM = "2730" Then
'                                    Debug.Print ("")
'                                End If
'WRITE DLOG ARRAY

                                If DLOG_INDEX <> 0 And CURR_LINE_DLOG = True And NEXT_LINE_DLOG = False Then 'Array contains something
                                    
                                    'remove "MODE>" or "MODE<" from limit lines
'                                    If LIM_INDEX > 0 Then
'                                        For i = 0 To UBound(LIM_LINE_ARR)
'                                            Call Remove_Extra_Mode_Conditions(LIM_LINE_ARR(i), LIM_LINE_ARR(i))
'                                        Next i
'                                    End If
                                    
'                                    For i = 0 To UBound(DLOG_LINE_ARR)
'                                       Call Check_Mode(DLOG_LINE_ARR(i), i, True)
'                                    Next i
                                                                        
                                    LIM_LINE = "" ' force to search for limit line
                                    
                                    For i = 0 To UBound(DLOG_LINE_ARR)
                                        
                                        'MODE conditions
                                        Call Mode_Filter(DLOG_LINE_ARR(i), DLOG_LINE_ARR(i))
                                        
                                        If DLOG_LINE_ARR(i) <> "" Then 'ensure that the field is not empty
                                        
                                            'Call Extract_Tnum(DLOG_LINE_ARR(i), tnum)
                                        
                                            Call Search_For_Lim_Lines(Line, x, lines)
                                            
                                            UTL = Trim(Getstring(LIM_LINE, ">"))
                                            LTL = Trim(Getstring(LIM_LINE, "<"))
                                        
                                            linenum = Get_LineNum(DLOG_LINE_ARR(i))
                                            
                                            DLOG_LINE_ARR(i) = Getstring(DLOG_LINE_ARR(i), """")
                                            
                                            'Parameter Unit
                                            UTL_unit = Strip(UTL, False)
                                            LTL_unit = Strip(LTL, False)
                                            
                                            UTL_Val = Strip(UTL, True)
                                            LTL_Val = Strip(LTL, True)
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                                 
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(UTL, lines, x, True, False)
                                                If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(LTL, lines, x, False, True)
                                                If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                'PREV_INDEX = x
                                                
                                            End If 'search for variable limits
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    UTL_Val = UTL_Val1
                                                    UTL_unit = UTL_unit1
                                                End If
                                                If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    LTL_Val = LTL_Val1
                                                    LTL_unit = LTL_unit1
                                                End If
                                                UTL_Val1 = ""
                                                LTL_Val1 = ""
                                                UTL_unit1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If UTL_unit = LTL_unit Then
                                                test_unit = LTL_unit
                                            ElseIf UTL_unit = "" Then
                                                test_unit = LTL_unit
                                            ElseIf LTL_unit = "" Then
                                                test_unit = UTL_unit
                                            Else 'in case two different scaling are used for LL & UL
                                                test_unit = CStr(LTL_unit & "," & UTL_unit)
                                            End If
                                            
                                            Call Assess_Comments
                                            Call Gen_Tname_Comment
                                            
                                            rng.offset(n, col_linenum).value = linenum
                                            rng.offset(n, col_tnum).value = tnum
                                            rng.offset(n, col_tname).value = Trim(DLOG_LINE_ARR(i)) ' TNAME
                                                rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                            rng.offset(n, col_ul_val).value = UTL_Val
                                            rng.offset(n, col_ll_val).value = LTL_Val
                                            If UTL_Val <> "" And UTL_note <> "" Then
                                                rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            If LTL_Val <> "" And LTL_note <> "" Then
                                                rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            rng.offset(n, col_unit).value = test_unit
                                            rng.offset(n, col_ul).value = UTL
                                            rng.offset(n, col_ll).value = LTL
                                        
                                            rng.offset(n, col_comms).value = Comments
                                            If UTL <> "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL <> "" And LTL = "" Then
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL = "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            Else
                                                rng.offset(n, col_ll_vars).value = ""
                                                rng.offset(n, col_ul_vars).value = ""
                                            End If

                                            n = n + 1 'advance to next row
                                            total_dlog_counter = total_dlog_counter + 1
                                            
                                            'clear once written
                                            tnum = ""
                                            TNAME_COMMENT = ""
                                            COMMENTS_UL = ""
                                            COMMENTS_LL = ""
                                            Comments = ""
                                            UTL = ""
                                            LTL = ""
                                            UTL_Val = ""
                                            LTL_Val = ""
                                            UTL_note = ""
                                            LTL_note = ""
                                            test_unit = ""
                                            
                                        End If
                                        
                                        Call Clean_up_vars 'clear limit vars
                                        
                                    Next i
                                End If

'NON-CONDITIONAL DLOG
                                'if conditional dlog, use the limits on all of them
                                If DLOG_INDEX = 0 And DLOG_LINE <> "" Then 'DLOG not conditional
                                    'Rng.Offset(n, col_tname).Value = DLOG_LINE ' TNAME
                                    
                                    'write dlog name repeatitively as well as all the limit conditions
                                    If LIM_INDEX > 0 Then  'lims array not empty
                                    
                                        'remove "MODE>" or "MODE<" from limit lines
                                        'For i = 0 To UBound(LIM_LINE_ARR)
                                        '    Call Remove_Extra_Mode_Conditions(LIM_LINE_ARR(i), LIM_LINE_ARR(i))
                                        'Next i
                                    
                                        'MODE conditions
'                                        For i = 0 To UBound(LIM_LINE_ARR)
'                                           Call Check_Mode(LIM_LINE_ARR(i), i, False)
'                                        Next i

                                        'MODE conditions
                                        LIM_LINE_MATCH_DLOG = False
                                    
                                        For i = 0 To UBound(lim_line_arr)
                                            
                                            Call Mode_Filter(lim_line_arr(i), lim_line_arr(i))
                                            
                                            'Bug found: if the next datalog does not match, it blanks the limit array element
                                            If DLOG_MATCH_LIM(DLOG_LINE4CHECK, lim_line_arr(i)) = True Then
                                                lim_line_arr(i) = lim_line_arr(i)
                                                LIM_LINE_MATCH = True
                                                LIM_LINE_MATCH_DLOG = LIM_LINE_MATCH_DLOG Or LIM_LINE_MATCH
                                            Else
                                                LIM_LINE_MATCH = False
                                            End If
                                            
                                            LIM_LINE_COMM = lim_line_arr(i)
                                            
                                            'remove MODE<, MODE> and MODE<> from lines so that it will not be detected as limits
                                            'Call Remove_Extra_Mode_Conditions(lim_line_arr(i), lim_line_arr(i))
                                            
                                            Call Gen_Tname_Comment
                                            
                                            s = InStr(1, lim_line_arr(i), " OR ")
                                            t = InStr(1, lim_line_arr(i), " AND ")
                                            If s > 0 And t = 0 Then
                                                UTL = Trim(Getstring(lim_line_arr(i), ">"))
                                                LTL = Trim(Getstring(lim_line_arr(i), "<"))
                                            ElseIf t > 0 And s = 0 Then
                                                UTL = Trim(Getstring(lim_line_arr(i), "<"))
                                                LTL = Trim(Getstring(lim_line_arr(i), ">"))
                                            Else 'default
                                                UTL = Trim(Getstring(lim_line_arr(i), "<"))
                                                LTL = Trim(Getstring(lim_line_arr(i), ">"))
                                            End If
                                            
                                            'Parameter Unit
                                            UTL_unit = Strip(UTL, False)
                                            LTL_unit = Strip(LTL, False)
                                            
                                            UTL_Val = Strip(UTL, True)
                                            LTL_Val = Strip(LTL, True)
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                            
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(UTL, lines, x, True, False)
                                                If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(LTL, lines, x, False, True)
                                                If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                'PREV_INDEX = x
                                                     
                                            End If 'search for variable limits
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    UTL_Val = UTL_Val1
                                                    UTL_unit = UTL_unit1
                                                End If
                                                If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    LTL_Val = LTL_Val1
                                                    LTL_unit = LTL_unit1
                                                End If
                                                UTL_Val1 = ""
                                                LTL_Val1 = ""
                                                UTL_unit1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If UTL_unit = LTL_unit Then
                                                test_unit = LTL_unit
                                            ElseIf UTL_unit = "" Then
                                                test_unit = LTL_unit
                                            ElseIf LTL_unit = "" Then
                                                test_unit = UTL_unit
                                            Else 'in case two different scaling are used for LL & UL
                                                test_unit = CStr(LTL_unit & "," & UTL_unit)
                                            End If
                                            
                                            If lim_line_arr(i) <> "" And LIM_LINE_MATCH = True Then
                                                
                                                rng.offset(n, col_linenum).value = linenum
                                                rng.offset(n, col_tnum).value = tnum
                                                rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                    rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                    rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                                rng.offset(n, col_ul_val).value = UTL_Val
                                                rng.offset(n, col_ll_val).value = LTL_Val
                                                If UTL_Val <> "" And UTL_note <> "" Then
                                                    rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                    rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                                End If
                                                If LTL_Val <> "" And LTL_note <> "" Then
                                                    rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                    rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                                End If
                                                rng.offset(n, col_unit).value = test_unit
                                                rng.offset(n, col_ul).value = UTL
                                                rng.offset(n, col_ll).value = LTL
                                                
                                                's = InStr(1, LIM_LINE_ARR(i), "GO TO")
                                                If InStr(1, lim_line_arr(i), linenum) > 0 And s > 0 Then 'checking if the conditions go to the dlog line number
                                                    rng.offset(n, col_comms).value = "Condition(" & i + 1 & "): " & lim_line_arr(i)
                                                ElseIf InStr(1, lim_line_arr(i), "THEN FAIL") > 0 Or InStr(1, lim_line_arr(i), "THEN  FAIL") > 0 Then
                                                    rng.offset(n, col_comms).value = "Condition(" & i + 1 & "): " & lim_line_arr(i)
                                                End If
                                            
                                                'Rng.Offset(n, col_comms).Value = COMMENTS
                                                
                                                If UTL <> "" And LTL <> "" Then
                                                    rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                    rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                                ElseIf UTL <> "" And LTL = "" Then
                                                    rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                                ElseIf UTL = "" And LTL <> "" Then
                                                    rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                Else
                                                    rng.offset(n, col_ll_vars).value = ""
                                                    rng.offset(n, col_ul_vars).value = ""
                                                End If
    
                                                n = n + 1
                                                total_dlog_counter = total_dlog_counter + 1
                                                
                                                'clear once written
                                                tnum = ""
                                                TNAME_COMMENT = ""
                                                COMMENTS_UL = ""
                                                COMMENTS_LL = ""
                                                Comments = ""
                                                UTL = ""
                                                LTL = ""
                                                UTL_Val = ""
                                                LTL_Val = ""
                                                UTL_note = ""
                                                LTL_note = ""
                                                test_unit = ""
                                                
                                            End If
                                            
                                            Call Clean_up_vars 'clear limit vars
                                            
                                        Next i
'If the DLOG does not match any of
'the elements of the limit array then
'it will just try to do the usual reverse
'search.
                                        If LIM_LINE_MATCH_DLOG = False And i = UBound(lim_line_arr) + 1 Then
                                            
                                            Call Search_For_Lim_Lines(Line, x, lines)
                                                
                                            UTL = Trim(Getstring(LIM_LINE, ">"))
                                            LTL = Trim(Getstring(LIM_LINE, "<"))
                                        
                                            'Parameter Unit
                                            UTL_unit = Strip(UTL, False)
                                            LTL_unit = Strip(LTL, False)
                                            
                                            UTL_Val = Strip(UTL, True)
                                            LTL_Val = Strip(LTL, True)
                                    
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                             
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(UTL, lines, x, True, False)
                                                If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(LTL, lines, x, False, True)
                                                If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                'PREV_INDEX = x
                                            
                                            End If
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    UTL_Val = UTL_Val1
                                                    UTL_unit = UTL_unit1
                                                End If
                                                If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    LTL_Val = LTL_Val1
                                                    LTL_unit = LTL_unit1
                                                End If
                                                UTL_Val1 = ""
                                                LTL_Val1 = ""
                                                UTL_unit1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If UTL_unit = LTL_unit Then
                                                test_unit = LTL_unit
                                            ElseIf UTL_unit = "" Then
                                                test_unit = LTL_unit
                                            ElseIf LTL_unit = "" Then
                                                test_unit = UTL_unit
                                            Else 'in case two different scaling are used for LL & UL
                                                test_unit = CStr(LTL_unit & "," & UTL_unit)
                                            End If
                                            
                                            Call Assess_Comments
                                            Call Gen_Tname_Comment
                                            
                                            rng.offset(n, col_linenum).value = linenum
                                            rng.offset(n, col_tnum).value = tnum
                                            rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                            rng.offset(n, col_ul_val).value = UTL_Val
                                            rng.offset(n, col_ll_val).value = LTL_Val
                                            If UTL_Val <> "" And UTL_note <> "" Then
                                                rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            If LTL_Val <> "" And LTL_note <> "" Then
                                                rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            rng.offset(n, col_unit).value = test_unit
                                            rng.offset(n, col_ul).value = UTL
                                            rng.offset(n, col_ll).value = LTL
    
                                            rng.offset(n, col_comms).value = Comments
                                            If UTL <> "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL <> "" And LTL = "" Then
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL = "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            Else
                                                rng.offset(n, col_ll_vars).value = ""
                                                rng.offset(n, col_ul_vars).value = ""
                                            End If
    
                                            n = n + 1 'advance to next row
                                            total_dlog_counter = total_dlog_counter + 1
    
                                            'clear once written
                                            tnum = ""
                                            TNAME_COMMENT = ""
                                            COMMENTS_UL = ""
                                            COMMENTS_LL = ""
                                            Comments = ""
                                            UTL = ""
                                            LTL = ""
                                            UTL_Val = ""
                                            LTL_Val = ""
                                            UTL_note = ""
                                            LTL_note = ""
                                            test_unit = ""
                                            LIM_LINE4CHECK = ""
                                            LIM_LINE = ""

                                            Call Clean_up_vars 'clear limit vars
                                        
                                        End If
                                        
                                        If LIM_LINE_MATCH = True Or NEXT_LINE_DLOG = False Then
                                        
                                            LIM_INDEX = 0 'reset limit line array
                                        
                                            'Clear array contents after being written
                                            For i = 0 To UBound(lim_line_arr)
                                                lim_line_arr(i) = ""
                                            Next i
                                            
                                        End If

'PREVIOUS LINE IS ONLY FAIL
'suggesting that previous lines are line arrays

                                    ElseIf PREV_FAIL_FLAG = True Then

                                        'MODE conditions
'                                        For i = 0 To UBound(LIM_LINE_ARR)
'                                           Call Check_Mode(LIM_LINE_ARR(i), i, False)
'                                        Next i
                                        LIM_LINE_MATCH_DLOG = False
                                        
                                        For i = UBound(lim_line_arr) To 0 Step -1
                                            
                                            'Bug found: if the next datalog does not match, it blanks the limit array element
                                            If DLOG_MATCH_LIM(DLOG_LINE4CHECK, lim_line_arr(i)) = True Then
                                                lim_line_arr(i) = lim_line_arr(i)
                                                LIM_LINE_MATCH = True
                                                LIM_LINE_MATCH_DLOG = LIM_LINE_MATCH_DLOG Or LIM_LINE_MATCH
                                            Else
                                                LIM_LINE_MATCH = False
                                            End If
                                            
                                            'MODE conditions
                                            Call Mode_Filter(lim_line_arr(i), lim_line_arr(i))
                                            
                                            LIM_LINE_COMM = lim_line_arr(i)
                                            
                                            'remove MODE<, MODE> and MODE<> from lines so that it will not be detected as limits
                                            'Call Remove_Extra_Mode_Conditions(lim_line_arr(i), lim_line_arr(i))
                                            
                                            'Call Assess_Comments
                                            Call Gen_Tname_Comment
                                            
                                            s = InStr(1, lim_line_arr(i), " OR ")
                                            t = InStr(1, lim_line_arr(i), " AND ")
                                            If s > 0 And t = 0 Then
                                                UTL = Trim(Getstring(lim_line_arr(i), ">"))
                                                LTL = Trim(Getstring(lim_line_arr(i), "<"))
                                            ElseIf t > 0 And s = 0 Then
                                                UTL = Trim(Getstring(lim_line_arr(i), "<"))
                                                LTL = Trim(Getstring(lim_line_arr(i), ">"))
                                            Else 'default
                                                UTL = Trim(Getstring(lim_line_arr(i), "<"))
                                                LTL = Trim(Getstring(lim_line_arr(i), ">"))
                                            End If

                                            'Parameter Unit
                                            UTL_unit = Strip(UTL, False)
                                            LTL_unit = Strip(LTL, False)
                                            
                                            UTL_Val = Strip(UTL, True)
                                            LTL_Val = Strip(LTL, True)
                                                                                      
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                            
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(UTL, lines, x, True, False)
                                                If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(LTL, lines, x, False, True)
                                                If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                'PREV_INDEX = x
                                                
                                            End If 'search for variable limits
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    UTL_Val = UTL_Val1
                                                    UTL_unit = UTL_unit1
                                                End If
                                                If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    LTL_Val = LTL_Val1
                                                    LTL_unit = LTL_unit1
                                                End If
                                                UTL_Val1 = ""
                                                LTL_Val1 = ""
                                                UTL_unit1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If UTL_unit = LTL_unit Then
                                                test_unit = LTL_unit
                                            ElseIf UTL_unit = "" Then
                                                test_unit = LTL_unit
                                            ElseIf LTL_unit = "" Then
                                                test_unit = UTL_unit
                                            Else 'in case two different scaling are used for LL & UL
                                                test_unit = CStr(LTL_unit & "," & UTL_unit)
                                            End If
                                        
                                            
                                            If lim_line_arr(i) <> "" And LIM_LINE_MATCH = True Then

                                                rng.offset(n, col_linenum).value = linenum
                                                rng.offset(n, col_tnum).value = tnum
                                                rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                    rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                    rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                                rng.offset(n, col_ul_val).value = UTL_Val
                                                rng.offset(n, col_ll_val).value = LTL_Val
                                                If UTL_Val <> "" And UTL_note <> "" Then
                                                    rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                    rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                                End If
                                                If LTL_Val <> "" And LTL_note <> "" Then
                                                    rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                    rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                                End If
                                                rng.offset(n, col_unit).value = test_unit
                                                rng.offset(n, col_ul).value = UTL
                                                rng.offset(n, col_ll).value = LTL
                                                
                                                If InStr(1, lim_line_arr(i), linenum) > 0 Then 'checking if the conditions "GO TO" the dlog line number
                                                    rng.offset(n, col_comms).value = "Condition(" & (UBound(lim_line_arr) - i) + 1 & "): " & lim_line_arr(i) ' reverse number
                                                End If
                                                
                                                'Rng.Offset(n, col_comms).Value = COMMENTS
                                                
                                                If UTL <> "" And LTL <> "" Then
                                                    rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                    rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                                ElseIf UTL <> "" And LTL = "" Then
                                                    rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                                ElseIf UTL = "" And LTL <> "" Then
                                                    rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                Else
                                                    rng.offset(n, col_ll_vars).value = ""
                                                    rng.offset(n, col_ul_vars).value = ""
                                                End If
    
                                                n = n + 1
                                                total_dlog_counter = total_dlog_counter + 1
                                                
                                                'clear once written
                                                tnum = ""
                                                TNAME_COMMENT = ""
                                                COMMENTS_UL = ""
                                                COMMENTS_LL = ""
                                                Comments = ""
                                                UTL = ""
                                                LTL = ""
                                                UTL_Val = ""
                                                LTL_Val = ""
                                                UTL_note = ""
                                                LTL_note = ""
                                                test_unit = ""
                                                LIM_LINE4CHECK = ""
                                                LIM_LINE = ""
                                                
                                            End If
                                            
                                           
                                            Call Clean_up_vars 'clear limit vars
                                            
                                        Next i
                                        
'If the DLOG does not match any of
'the elements of the limit array then
'it will just try to do the usual reverse
'search.
                                        If LIM_LINE_MATCH_DLOG = False And i = UBound(lim_line_arr) + 1 Then
                                            
                                            Call Search_For_Lim_Lines(Line, x, lines)
                                                
                                            UTL = Trim(Getstring(LIM_LINE, ">"))
                                            LTL = Trim(Getstring(LIM_LINE, "<"))
                                                                         
                                            'Parameter Unit
                                            UTL_unit = Strip(UTL, False)
                                            LTL_unit = Strip(LTL, False)
                                            
                                            UTL_Val = Strip(UTL, True)
                                            LTL_Val = Strip(LTL, True)
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                             
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(UTL, lines, x, True, False)
                                                If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(LTL, lines, x, False, True)
                                                If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                'PREV_INDEX = x
                                            
                                            End If
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    UTL_Val = UTL_Val1
                                                    UTL_unit = UTL_unit1
                                                End If
                                                If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    LTL_Val = LTL_Val1
                                                    LTL_unit = LTL_unit1
                                                End If
                                                UTL_Val1 = ""
                                                LTL_Val1 = ""
                                                UTL_unit1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If UTL_unit = LTL_unit Then
                                                test_unit = LTL_unit
                                            ElseIf UTL_unit = "" Then
                                                test_unit = LTL_unit
                                            ElseIf LTL_unit = "" Then
                                                test_unit = UTL_unit
                                            Else 'in case two different scaling are used for LL & UL
                                                test_unit = CStr(LTL_unit & "," & UTL_unit)
                                            End If
                                            
                                            Call Assess_Comments
                                            Call Gen_Tname_Comment
                                            
                                            rng.offset(n, col_linenum).value = linenum
                                            rng.offset(n, col_tnum).value = tnum
                                            rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                            rng.offset(n, col_ul_val).value = UTL_Val
                                            rng.offset(n, col_ll_val).value = LTL_Val
                                            If UTL_Val <> "" And UTL_note <> "" Then
                                                rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            If LTL_Val <> "" And LTL_note <> "" Then
                                                rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            rng.offset(n, col_unit).value = test_unit
                                            rng.offset(n, col_ul).value = UTL
                                            rng.offset(n, col_ll).value = LTL
    
                                            rng.offset(n, col_comms).value = Comments
                                            If UTL <> "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL <> "" And LTL = "" Then
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL = "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            Else
                                                rng.offset(n, col_ll_vars).value = ""
                                                rng.offset(n, col_ul_vars).value = ""
                                            End If
    
                                            n = n + 1 'advance to next row
                                            total_dlog_counter = total_dlog_counter + 1
    
                                            'clear once written
                                            tnum = ""
                                            TNAME_COMMENT = ""
                                            COMMENTS_UL = ""
                                            COMMENTS_LL = ""
                                            Comments = ""
                                            UTL = ""
                                            LTL = ""
                                            UTL_Val = ""
                                            LTL_Val = ""
                                            UTL_note = ""
                                            LTL_note = ""
                                            test_unit = ""

                                            Call Clean_up_vars 'clear limit vars
                                        
                                        End If

                                        
                                        If LIM_LINE_MATCH = True Or NEXT_LINE_DLOG = False Then
                                        
                                            LIM_INDEX = 0 'reset limit line array
                                        
                                            'Clear array contents after being written
                                            For i = 0 To UBound(lim_line_arr)
                                                lim_line_arr(i) = ""
                                            Next i
                                            
                                        End If
                                        
                                    
'LIMITS ARE NOT CONDITIONAL/ not dependent on MODES
'No "MODE" found on the limit line
                                     ElseIf LIM_INDEX = 0 And (PREV_FAIL_FLAG = False Or PREV_LINE_DLOG = True) And LIM_LINE = "" And DLOG_LINE <> "" Then
                                        
                                        If LTL = "" And UTL = "" Then
                                            
                                            Call Search_For_Lim_Lines(Line, x, lines)
                                                
                                            UTL = Trim(Getstring(LIM_LINE, ">"))
                                            LTL = Trim(Getstring(LIM_LINE, "<"))
                                    
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                              
                                                Call Search_Limits_Vars(UTL, lines, x, True, False)
                                                Call Search_Limits_Vars(LTL, lines, x, False, True)
                                            
                                            End If
                                        
                                        End If
                                        
                                        'Parameter Unit
                                        UTL_unit = Strip(UTL, False)
                                        LTL_unit = Strip(LTL, False)
                                        
                                        UTL_Val = Strip(UTL, True)
                                        LTL_Val = Strip(LTL, True)
                                        
                                        If FIND_VAR_LIMS_MATCH = True Then
                                            If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                UTL_Val = UTL_Val1
                                                UTL_unit = UTL_unit1
                                            End If
                                            If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                LTL_Val = LTL_Val1
                                                LTL_unit = LTL_unit1
                                            End If
                                            UTL_Val1 = ""
                                            LTL_Val1 = ""
                                            UTL_unit1 = ""
                                            LTL_unit1 = ""
                                        End If
                                        
                                        If UTL_unit = LTL_unit Then
                                            test_unit = LTL_unit
                                        ElseIf UTL_unit = "" Then
                                            test_unit = LTL_unit
                                        ElseIf LTL_unit = "" Then
                                            test_unit = UTL_unit
                                        Else 'in case two different scaling are used for LL & UL
                                            test_unit = CStr(LTL_unit & "," & UTL_unit)
                                        End If
                                        
                                        Call Assess_Comments
                                        Call Gen_Tname_Comment
                                        
                                        rng.offset(n, col_linenum).value = linenum
                                        rng.offset(n, col_tnum).value = tnum
                                        rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                            rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                            rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                        rng.offset(n, col_ul_val).value = UTL_Val
                                        rng.offset(n, col_ll_val).value = LTL_Val
                                        If UTL_Val <> "" And UTL_note <> "" Then
                                            rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                            rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                        End If
                                        If LTL_Val <> "" And LTL_note <> "" Then
                                            rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                            rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                        End If
                                        rng.offset(n, col_unit).value = test_unit
                                        rng.offset(n, col_ul).value = UTL
                                        rng.offset(n, col_ll).value = LTL

                                        rng.offset(n, col_comms).value = Comments
                                        If UTL <> "" And LTL <> "" Then
                                            rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                        ElseIf UTL <> "" And LTL = "" Then
                                            rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                        ElseIf UTL = "" And LTL <> "" Then
                                            rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                        Else
                                            rng.offset(n, col_ll_vars).value = ""
                                            rng.offset(n, col_ul_vars).value = ""
                                        End If

                                        n = n + 1 'advance to next row
                                        total_dlog_counter = total_dlog_counter + 1

                      'Clear values that were already written in the excel sheet.
                                        tnum = ""
                                        TNAME_COMMENT = ""
                                        COMMENTS_UL = ""
                                        COMMENTS_LL = ""
                                        Comments = ""
                                        UTL = ""
                                        LTL = ""
                                        UTL_Val = ""
                                        LTL_Val = ""
                                        UTL_note = ""
                                        LTL_note = ""
                                        test_unit = ""

                                        Call Clean_up_vars 'clear limit vars

'EVERYTHING ELSE
'SINGLE DLOG and SINLGE LIM LINES
                                    Else
                                        
                                        If DLOG_LINE <> "" Then DLOG_LINE_COMM = Line
                                        
                                        UTL = Trim(Getstring(LIM_LINE, ">"))
                                        LTL = Trim(Getstring(LIM_LINE, "<"))

                                        
                                        'Parameter Unit
                                        UTL_unit = Strip(UTL, False)
                                        LTL_unit = Strip(LTL, False)
                                        
                                        UTL_Val = Strip(UTL, True)
                                        LTL_Val = Strip(LTL, True)
                                                                    
                                        If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                        
                                            LIM_VARS_INDEX = 0 'reset
                                            Call Search_Limits_Vars(UTL, lines, x, True, False)
                                            If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                            LIM_VARS_INDEX = 0 'reset
                                            Call Search_Limits_Vars(LTL, lines, x, False, True)
                                            If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                            'PREV_INDEX = x
                                            
                                        End If
                                                                               
                                        If FIND_VAR_LIMS_MATCH = True Then
                                            If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                UTL_Val = UTL_Val1
                                                UTL_unit = UTL_unit1
                                            End If
                                            If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                LTL_Val = LTL_Val1
                                                LTL_unit = LTL_unit1
                                            End If
                                            UTL_Val1 = ""
                                            LTL_Val1 = ""
                                            UTL_unit1 = ""
                                            LTL_unit1 = ""
                                        End If
                                        
                                        If UTL_unit = LTL_unit Then
                                            test_unit = LTL_unit
                                        ElseIf UTL_unit = "" Then
                                            test_unit = LTL_unit
                                        ElseIf LTL_unit = "" Then
                                            test_unit = UTL_unit
                                        Else 'in case two different scaling are used for LL & UL
                                            test_unit = CStr(LTL_unit & "," & UTL_unit)
                                        End If
                                        
                                        Call Assess_Comments
                                        Call Gen_Tname_Comment
                                        
                                        rng.offset(n, col_linenum).value = linenum
                                        rng.offset(n, col_tnum).value = tnum
                                        rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                            rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                            rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                        rng.offset(n, col_ul_val).value = UTL_Val
                                        rng.offset(n, col_ll_val).value = LTL_Val
                                        If UTL_Val <> "" And UTL_note <> "" Then
                                            rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                            rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                        End If
                                        If LTL_Val <> "" And LTL_note <> "" Then
                                            rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                            rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                        End If
                                        rng.offset(n, col_unit).value = test_unit
                                        rng.offset(n, col_ul).value = UTL 'Upper limit
                                        rng.offset(n, col_ll).value = LTL 'Lower Limit
                                        
                                        rng.offset(n, col_comms).value = Comments
                                        If UTL <> "" And LTL <> "" Then
                                            rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                        ElseIf UTL <> "" And LTL = "" Then
                                            rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                        ElseIf UTL = "" And LTL <> "" Then
                                            rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                        Else
                                            rng.offset(n, col_ll_vars).value = ""
                                            rng.offset(n, col_ul_vars).value = ""
                                        End If

                                        n = n + 1 'advance to next row
                                        total_dlog_counter = total_dlog_counter + 1
                                        
                    'Clear values that were already written in the excel sheet.
                                        tnum = ""
                                        TNAME_COMMENT = ""
                                        COMMENTS_UL = ""
                                        COMMENTS_LL = ""
                                        Comments = ""
                                        UTL = ""
                                        LTL = ""
                                        UTL_Val = ""
                                        LTL_Val = ""
                                        UTL_note = ""
                                        LTL_note = ""
                                        test_unit = ""
                                        LIM_LINE = ""
                                        LIM_LINE4CHECK = ""
                                        
                                        Call Clean_up_vars 'clear limit vars
                                        
                                        'cell_add_focus = "A" & n
                                        'Application.Goto Rows(n), True
                                        
                                    End If
                                    
                                End If
                            
                            'End If 'x_count
                            End If 'COMMENT_FLAG
                        

                             ' Have all the keys been found? There are only 3 per file.
                             If n > UBound(lines) Then GoTo NextFile

                            prev_line = Line
                            PREV_LINE_DLOG = CURR_LINE_DLOG
                            PREV_LINE_LIMS = CURR_LINE_LIMS
                            PREV_FAIL_FLAG = CURR_FAIL_FLAG
                            PREV_IF_FLAG = CURR_IF_FLAG
                            PREV_GOTO_FLAG = CURR_GOTO_FLAG
                            PREV_THEN_FLAG = CURR_THEN_FLAG
                            
                            LIM_LINE = "" ' clear contents if no lims found
                            DLOG_LINE = ""
                            VAR2DLOG_COMMENT = ""
                                                       
                        End If
                       
                    'Call Clean_up_vars 'clear limit vars
                       
                    'Scroll down everytime the view is filled.
                    ActiveSheet.Cells(ActiveSheet.Rows.count, Selection.Column).End(xlUp).Select
                        
                    line_counter = line_counter + 1
                    percent_complete = (line_counter / total_line_count) * 100
                    'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " - Overall Progress: " & CInt(percent_complete) & "%"
                    'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " ETR: " & Format(TimeRemaining, "hh:mm:ss")
                    parser_main.progress_bar.Width = (line_counter / total_line_count) * 160
                    
                    Elapsed = StartTime - Now
                    TimeRemaining = (100 - percent_complete) * Elapsed / percent_complete
                    'parser_main.time_remaining.Caption = Format(TimeRemaining, "hh:mm:ss")
                    parser_main.time_remaining.Caption = CInt(percent_complete) & "%"
                    rem_time = Split(Format(TimeRemaining, "hh:mm:ss"), ":")
                    
                    hours = CInt(rem_time(0))
                    minutes = CInt(rem_time(1))
                    seconds = CInt(rem_time(2))
                    
                    If (line_counter Mod 10) = 0 Then ' every 100 lines only
                        If hours > 0 Then
                            parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                                & " - ETR: " & hours & " hrs, " & minutes & " mins, " & seconds & " secs left"
                        ElseIf minutes > 0 Then
                            parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                                & " - ETR: " & minutes & " mins, " & seconds & " secs left"
                        ElseIf seconds > 0 Then
                            parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                                & " - ETR: " & seconds & " secs left"
                        End If
                    End If
                       
                    Next x
                    
'                    ' Clear Valid STRs per file
'                    For j = 0 To UBound(VALID_STR)
'                        VALID_STR(i) = ""
'                    Next j
NextFile:
                    Worksheets(ws.Name).range("A:Z").Columns.AutoFit
                    Worksheets(ws.Name).Columns("I").ColumnWidth = 50
                    Worksheets(ws.Name).Columns("J").ColumnWidth = 50
                    Worksheets(ws.Name).Columns("D").ColumnWidth = 10
                    Worksheets(ws.Name).Columns("E").ColumnWidth = 10
                    Worksheets(ws.Name).Columns("G").ColumnWidth = 10
                    Worksheets(ws.Name).Columns("H").ColumnWidth = 10
                    
                    ' Reset the column counter.
                    n = 0
                    ' Advance to the next row on the worksheet.
                    Set rng = rng.offset(1, 0)
                    
                    Call FreezeCell ' Freeze pane
                    
                    Application.GoTo ActiveSheet.range("A1"), True
                    
                    Call Clean_up_vars 'clear limit vars

                Next File
                
        parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " - Parsing Complete"
                
        Post parser_main.output_log, vbCrLf & "-----------------------------------", False
        If file_cnt > 1 Then
            Post parser_main.output_log, vbCrLf & "Parsing of programs complete!", False
            'parser_main.output_log.Value = "Parsing of program(s) complete!"
        ElseIf file_cnt = 1 Then
            Post parser_main.output_log, vbCrLf & "Parsing of program complete!", False
        Else
            Post parser_main.output_log, vbCrLf & "No programs found to process. Try renaming your file to *.txt", False
        End If
        Post parser_main.output_log, vbCrLf & "-----------------------------------", False

        EndTime = Now
        Elapsed = EndTime - StartTime
        Post parser_main.output_log, vbCrLf & "Elapsed time: " & Format(Elapsed, "hh:mm:ss") & " (hh:mm:ss)", False

        Worksheets("Home").Activate
        MsgBox "Parsing of program(s) complete!", vbInformation, "Notification"
        
        
End Sub

Sub deletedatasheet(filename As String)
    Dim ws As Worksheet

    Application.DisplayAlerts = False
    For Each ws In ThisWorkbook.Sheets
        If ws.Name = filename Then
            ws.Delete
        End If
    Next
    Application.DisplayAlerts = True
End Sub
Public Function Getstring(ByVal sText As String, sDelimiter As String)
     'Store the position of the 1st and 2nd delimiter in the String
    Dim iPositionOfFirstDelimiter As Integer, iPositionOfSecondDelimiter As Integer
     'Store the length of the delimiter
    Dim iLenDelimiter As Integer
    Dim isDualLimits As Boolean 'have complete LL and UL
    Dim iPositionOfOr As Integer, count As Integer
    Dim iPositionOfThen As Integer, w As Integer, temp_str1_cntr As Integer, temp_str2_cntr As Integer
    Dim s As Integer, n As Integer, t As Integer
    Dim commentpos As Integer, temp_str1 As String, temp_str2 As String
    Dim y As String, ki As Integer, li As Integer, v As Integer, u As Integer
    Dim ku As Integer, lu As Integer, wu As Integer, ji As Integer, and_str As String
    Dim equals_GT_LT As Integer, var2dlog As String, chk As Integer
    Dim OR_cntr As Integer, AND_cntr As Integer
    
    var2dlog = VAR2DLOG_COMMENT
    temp_str1 = ""
    temp_str2 = ""
    
    On Error GoTo ErrorHandler
     'Deliver nothing if the function doesn't get a single usable parameter
     'otherwise you'd get an error later on
    If Len(sText) = 0 Or Len(sDelimiter) = 0 Then
        Getstring = ""
        Exit Function
    End If
    
    'remove the var selector from the string - 1.1.1.4
    'e.g.  IF L>2 THEN IF A2>0MA THEN GO TO 44460
    '2 is being extracted instead of 0MA
    If InStr(1, sText, VAR_S(0) & "<") <> 0 And VAR_S(0) <> "" And VAR_S(0) <> " " Then
        sText = Replace(sText, VAR_S(0) & "<", "")
    ElseIf InStr(1, sText, VAR_S(0) & ">") <> 0 And VAR_S(0) <> "" And VAR_S(0) <> " " Then
        sText = Replace(sText, VAR_S(0) & ">", "")
    End If
    
    If InStr(1, sText, VAR_S(1) & "<") <> 0 And VAR_S(1) <> "" And VAR_S(1) <> " " Then
        sText = Replace(sText, VAR_S(1) & "<", "")
    ElseIf InStr(1, sText, VAR_S(1) & ">") <> 0 And VAR_S(1) <> "" And VAR_S(1) <> " " Then
        sText = Replace(sText, VAR_S(1) & ">", "")
    End If
    
    If InStr(1, sText, VAR_S(2) & "<") <> 0 And VAR_S(2) <> "" And VAR_S(2) <> " " Then
        sText = Replace(sText, VAR_S(2) & "<", "")
    ElseIf InStr(1, sText, VAR_S(2) & ">") <> 0 And VAR_S(2) <> "" And VAR_S(2) <> " " Then
        sText = Replace(sText, VAR_S(2) & ">", "")
    End If
    
    
    If InStr(1, sText, "DLOG ") = 0 Then
    
'        'sText = "IF MODE2=1 AND (D<50UA OR D>500UA ) THEN FAIL" 'debug - removed on rev 1.1.1.8, replaced with a better algo below ****
'        '1.0.3.2 - remove the string next to AND so that AND would be detected when finding < > delimiters
'        ji = InStr(1, sText, " AND ")
'        If ji > 0 Then and_str = Mid(sText, 1, ji)
'        chk = InStr(1, and_str, var2dlog & ">") + InStr(1, and_str, var2dlog & "<") _
'            + InStr(1, and_str, var2dlog & " <") + InStr(1, and_str, var2dlog & " >") _
'            + InStr(1, and_str, "(" & var2dlog & ")" & "<") + InStr(1, and_str, "(" & var2dlog & ")" & ">") _
'            + InStr(1, and_str, "(" & var2dlog & ")" & " <") + InStr(1, and_str, "(" & var2dlog & ")" & " >") _
'            + InStr(1, and_str, "(" & var2dlog & " )" & " <") + InStr(1, and_str, "(" & var2dlog & " )" & " >") _
'            + InStr(1, and_str, "( " & var2dlog & ")" & "<") + InStr(1, and_str, "( " & var2dlog & ")" & ">") _
'            + InStr(1, and_str, "( " & var2dlog & " )" & "<") + InStr(1, and_str, "( " & var2dlog & " )" & ">")
'        If chk = 0 And ji > 0 And InStr(1, sText, " DLOG ") = 0 Then
'            sText = Mid(sText, ji + 5, Len(sText) - (ji + 2))
'        End If
        
'        'if still has an AND '1.0.3.2 ' - removed on rev 1.1.1.8, replaced with a better algo below ****
'        ji = InStr(1, sText, " AND ")
'        If ji > 0 Then and_str = Mid(sText, 1, ji)
'        chk = InStr(1, and_str, var2dlog & ">") + InStr(1, and_str, var2dlog & "<") _
'            + InStr(1, and_str, var2dlog & " <") + InStr(1, and_str, var2dlog & " >") _
'            + InStr(1, and_str, "(" & var2dlog & ")" & "<") + InStr(1, and_str, "(" & var2dlog & ")" & ">") _
'            + InStr(1, and_str, "(" & var2dlog & ")" & " <") + InStr(1, and_str, "(" & var2dlog & ")" & " >") _
'            + InStr(1, and_str, "(" & var2dlog & " )" & " <") + InStr(1, and_str, "(" & var2dlog & " )" & " >") _
'            + InStr(1, and_str, "( " & var2dlog & ")" & "<") + InStr(1, and_str, "( " & var2dlog & ")" & ">") _
'            + InStr(1, and_str, "( " & var2dlog & " )" & "<") + InStr(1, and_str, "( " & var2dlog & " )" & ">")
'        If chk = 0 And ji > 0 And InStr(1, sText, " DLOG ") = 0 Then
'            sText = Mid(sText, ji + 5, Len(sText) - (ji + 2))
'        End If
        
        '1.1.1.8 - multiple OR/AND/THEN prior the actual limits ##########################################################
        'IF K6=1 OR K6=3 OR K6=4 OR K6=6 THEN IF D>2UA OR D<-2UA THEN FAIL
        'Split the line between OR's then check if the left side has the var2dlog
        'sText = "IF K6=1 OR K6=3 OR K6=4 OR K6=6 THEN IF D>2UA OR D<-2UA THEN FAIL"
        'sText = "IF K6=1 AND K6=3 AND K6=4 AND K6=6 THEN IF D>2UA OR D<-2UA THEN FAIL"
        'sText = "IF K6=1 THEN K6=3 THEN K6=4 THEN K6=6 THEN IF X>2UA OR D<-2UA THEN FAIL"
        count = 0
        chk = 0
        ki = 1 'init to start
        If InStr(1, sText, " OR ") <> 0 Then
            While chk = 0 And count <> 10 And ki <> 0
                ki = InStr(1, sText, " OR ")
                If ki <> 0 Then temp_str1 = Mid(sText, ki + 4, Len(sText) - ki + 4)
                If ki <> 0 Then temp_str2 = Mid(sText, 1, ki + 3)
                chk = InStr(1, temp_str2, var2dlog & ">") + InStr(1, temp_str2, var2dlog & "<") _
                + InStr(1, temp_str2, var2dlog & " <") + InStr(1, temp_str2, var2dlog & " >") _
                + InStr(1, temp_str2, "(" & var2dlog & ")" & "<") + InStr(1, temp_str2, "(" & var2dlog & ")" & ">") _
                + InStr(1, temp_str2, "(" & var2dlog & ")" & " <") + InStr(1, temp_str2, "(" & var2dlog & ")" & " >") _
                + InStr(1, temp_str2, "(" & var2dlog & " )" & " <") + InStr(1, temp_str2, "(" & var2dlog & " )" & " >") _
                + InStr(1, temp_str2, "( " & var2dlog & ")" & "<") + InStr(1, temp_str2, "( " & var2dlog & ")" & ">") _
                + InStr(1, temp_str2, "( " & var2dlog & " )" & "<") + InStr(1, temp_str2, "( " & var2dlog & " )" & ">")
                If chk = 0 And ki <> 0 Then sText = temp_str1
                count = count + 1 'in case of infinite loop
            Wend
        End If
        
        count = 0
        chk = 0
        ki = 1 'init to start
        If InStr(1, sText, " AND ") <> 0 Then
            While chk = 0 And count <> 10 And ki <> 0
                ki = InStr(1, sText, " AND ")
                If ki <> 0 Then temp_str1 = Mid(sText, ki + 5, Len(sText) - ki + 5)
                If ki <> 0 Then temp_str2 = Mid(sText, 1, ki + 4)
                chk = InStr(1, temp_str2, var2dlog & ">") + InStr(1, temp_str2, var2dlog & "<") _
                + InStr(1, temp_str2, var2dlog & " <") + InStr(1, temp_str2, var2dlog & " >") _
                + InStr(1, temp_str2, "(" & var2dlog & ")" & "<") + InStr(1, temp_str2, "(" & var2dlog & ")" & ">") _
                + InStr(1, temp_str2, "(" & var2dlog & ")" & " <") + InStr(1, temp_str2, "(" & var2dlog & ")" & " >") _
                + InStr(1, temp_str2, "(" & var2dlog & " )" & " <") + InStr(1, temp_str2, "(" & var2dlog & " )" & " >") _
                + InStr(1, temp_str2, "( " & var2dlog & ")" & "<") + InStr(1, temp_str2, "( " & var2dlog & ")" & ">") _
                + InStr(1, temp_str2, "( " & var2dlog & " )" & "<") + InStr(1, temp_str2, "( " & var2dlog & " )" & ">")
                If chk = 0 And ki <> 0 Then sText = temp_str1
                count = count + 1 'in case of infinite loop
            Wend
        End If
        
        count = 0
        chk = 0
        ki = 1 'init to start
        If InStr(1, sText, " THEN ") <> 0 Then
            While chk = 0 And count <> 10 And ki <> 0
                ki = InStr(1, sText, " THEN ")
                If ki <> 0 Then temp_str1 = Mid(sText, ki + 6, Len(sText) - ki + 6)
                If ki <> 0 Then temp_str2 = Mid(sText, 1, ki + 5)
                chk = InStr(1, temp_str2, var2dlog & ">") + InStr(1, temp_str2, var2dlog & "<") _
                + InStr(1, temp_str2, var2dlog & " <") + InStr(1, temp_str2, var2dlog & " >") _
                + InStr(1, temp_str2, "(" & var2dlog & ")" & "<") + InStr(1, temp_str2, "(" & var2dlog & ")" & ">") _
                + InStr(1, temp_str2, "(" & var2dlog & ")" & " <") + InStr(1, temp_str2, "(" & var2dlog & ")" & " >") _
                + InStr(1, temp_str2, "(" & var2dlog & " )" & " <") + InStr(1, temp_str2, "(" & var2dlog & " )" & " >") _
                + InStr(1, temp_str2, "( " & var2dlog & ")" & "<") + InStr(1, temp_str2, "( " & var2dlog & ")" & ">") _
                + InStr(1, temp_str2, "( " & var2dlog & " )" & "<") + InStr(1, temp_str2, "( " & var2dlog & " )" & ">")
                If chk = 0 And ki <> 0 Then sText = temp_str1
                count = count + 1 'in case of infinite loop
            Wend
        End If
        '##################################################################################################################
        
        '################################################ 1.1.2.6 #########################################################
        ' IF A<3.5V OR A>6V OR AFLAG=1 THEN FAIL
        ' Parser currently returns 61 from "A>6V OR AFLAG=1" UL Extracted
        ' remove AGLAG=1
        
        'sText = "IF A<3.5V OR A>6V OR AFLAG=1 THEN FAIL"
        If InStr(1, sText, " OR ") <> 0 Then
            For li = Len(sText) To 1 Step -1
                ki = InStr(li, sText, " OR ")
                If ki <> 0 Then
                    temp_str1 = Mid(sText, ki + 4, Len(sText) - ki + 4)
                    temp_str2 = Mid(sText, 1, ki + 3)
                    chk = InStr(1, temp_str1, var2dlog & ">") + InStr(1, temp_str1, var2dlog & "<") _
                    + InStr(1, temp_str1, var2dlog & " <") + InStr(1, temp_str1, var2dlog & " >") _
                    + InStr(1, temp_str1, "(" & var2dlog & ")" & "<") + InStr(1, temp_str1, "(" & var2dlog & ")" & ">") _
                    + InStr(1, temp_str1, "(" & var2dlog & ")" & " <") + InStr(1, temp_str1, "(" & var2dlog & ")" & " >") _
                    + InStr(1, temp_str1, "(" & var2dlog & " )" & " <") + InStr(1, temp_str1, "(" & var2dlog & " )" & " >") _
                    + InStr(1, temp_str1, "( " & var2dlog & ")" & "<") + InStr(1, temp_str1, "( " & var2dlog & ")" & ">") _
                    + InStr(1, temp_str1, "( " & var2dlog & " )" & "<") + InStr(1, temp_str1, "( " & var2dlog & " )" & ">")
                    If chk = 0 Then
                        sText = temp_str2
                    Else
                        Exit For
                    End If
                End If
            Next li
        End If
        
        If InStr(1, sText, " AND ") <> 0 Then
            For li = Len(sText) To 1 Step -1
                ki = InStr(li, sText, " AND ")
                If ki <> 0 Then
                    temp_str1 = Mid(sText, ki + 5, Len(sText) - ki + 5)
                    temp_str2 = Mid(sText, 1, ki + 4)
                    chk = InStr(1, temp_str1, var2dlog & ">") + InStr(1, temp_str1, var2dlog & "<") _
                    + InStr(1, temp_str1, var2dlog & " <") + InStr(1, temp_str1, var2dlog & " >") _
                    + InStr(1, temp_str1, "(" & var2dlog & ")" & "<") + InStr(1, temp_str1, "(" & var2dlog & ")" & ">") _
                    + InStr(1, temp_str1, "(" & var2dlog & ")" & " <") + InStr(1, temp_str1, "(" & var2dlog & ")" & " >") _
                    + InStr(1, temp_str1, "(" & var2dlog & " )" & " <") + InStr(1, temp_str1, "(" & var2dlog & " )" & " >") _
                    + InStr(1, temp_str1, "( " & var2dlog & ")" & "<") + InStr(1, temp_str1, "( " & var2dlog & ")" & ">") _
                    + InStr(1, temp_str1, "( " & var2dlog & " )" & "<") + InStr(1, temp_str1, "( " & var2dlog & " )" & ">")
                    If chk = 0 Then
                        sText = temp_str2
                    Else
                        Exit For
                    End If
                End If
            Next li
        End If
        
        If InStr(1, sText, " THEN IF ") <> 0 Then
            For li = Len(sText) To 1 Step -1
                ki = InStr(li, sText, " THEN IF ")
                If ki <> 0 Then
                    temp_str1 = Mid(sText, ki + 9, Len(sText) - ki + 9)
                    temp_str2 = Mid(sText, 1, ki + 8)
                    chk = InStr(1, temp_str1, var2dlog & ">") + InStr(1, temp_str1, var2dlog & "<") _
                    + InStr(1, temp_str1, var2dlog & " <") + InStr(1, temp_str1, var2dlog & " >") _
                    + InStr(1, temp_str1, "(" & var2dlog & ")" & "<") + InStr(1, temp_str1, "(" & var2dlog & ")" & ">") _
                    + InStr(1, temp_str1, "(" & var2dlog & ")" & " <") + InStr(1, temp_str1, "(" & var2dlog & ")" & " >") _
                    + InStr(1, temp_str1, "(" & var2dlog & " )" & " <") + InStr(1, temp_str1, "(" & var2dlog & " )" & " >") _
                    + InStr(1, temp_str1, "( " & var2dlog & ")" & "<") + InStr(1, temp_str1, "( " & var2dlog & ")" & ">") _
                    + InStr(1, temp_str1, "( " & var2dlog & " )" & "<") + InStr(1, temp_str1, "( " & var2dlog & " )" & ">")
                    If chk = 0 Then
                        sText = temp_str2
                    Else
                        Exit For
                    End If
                End If
            Next li
        End If
        '##################################################################################################################

    
'        '********* 0.9.9.7 ************************************************************************************* Removed on rev 1.1.1.8, new algo above
'        'Detect two occurrences of 'THEN' and remove 1st THEN backwards - ver 0.9.9.7
'        ki = 0 '1st instance
'        li = 0 '2nd instance
'        ki = InStr(1, sText, " THEN ")
'        If ki > 0 Then
'            li = InStr(ki + 5, sText, " THEN ")
'        End If
'
'        'Detect two occurrences of 'OR' and remove 1st OR backwards - ver 0.9.9.7
'        ku = 0 '1st instance
'        lu = 0 '2nd instance
'        ku = InStr(1, sText, " OR ")
'        If ku > 0 Then
'            lu = InStr(ku + 3, sText, " OR ")
'        End If
'
'        v = InStr(1, sText, VAR2DLOG_COMMENT & ">") _
'            + InStr(1, sText, VAR2DLOG_COMMENT & " >") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & ")" & ">") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & ")" & " >") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & " )" & ">") _
'            + InStr(1, sText, "( " & VAR2DLOG_COMMENT & ")" & ">") _
'            + InStr(1, sText, "( " & VAR2DLOG_COMMENT & " )" & ">")
'
'        u = InStr(1, sText, VAR2DLOG_COMMENT & "<") _
'            + InStr(1, sText, VAR2DLOG_COMMENT & " <") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & ")" & "<") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & ")" & " <") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & " )" & "<") _
'            + InStr(1, sText, "( " & VAR2DLOG_COMMENT & ")" & "<") _
'            + InStr(1, sText, "( " & VAR2DLOG_COMMENT & " )" & "<")
'
'        w = InStr(1, sText, VAR2DLOG_COMMENT & "<>") _
'            + InStr(1, sText, VAR2DLOG_COMMENT & " <>") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & ")" & "<>") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & ")" & " <>") _
'            + InStr(1, sText, "(" & VAR2DLOG_COMMENT & " )" & "<>") _
'            + InStr(1, sText, "( " & VAR2DLOG_COMMENT & ")" & "<>") _
'            + InStr(1, sText, "( " & VAR2DLOG_COMMENT & " )" & "<>")
'
'        If li <> 0 And li > ki And ki <> 0 And v <> 0 And v > ki And u <> 0 And u > ki And w = 0 Then
'            sText = Mid(sText, ki + 5, Len(sText))
'        End If
'
'        If lu <> 0 And lu > ku And ku <> 0 And v <> 0 And v > ku And u <> 0 And u > ku And w = 0 Then
'            sText = Mid(sText, ku + 3, Len(sText))
'        End If
'
'        'Need to remove this extra OR
'        '4936    IF A1<-900MV OR A1>-350MV OR D>50MV THEN FAIL
'        If lu <> 0 Then
'            If InStr(lu, sText, VAR2DLOG_COMMENT & ">") = 0 And InStr(lu, sText, VAR2DLOG_COMMENT & "<") = 0 _
'                And InStr(lu, sText, VAR2DLOG_COMMENT & " >") = 0 And InStr(lu, sText, VAR2DLOG_COMMENT & " <") = 0 _
'                And InStr(lu, sText, VAR2DLOG_COMMENT & ")>") = 0 And InStr(lu, sText, VAR2DLOG_COMMENT & ")<") = 0 _
'                And InStr(lu, sText, VAR2DLOG_COMMENT & ") >") = 0 And InStr(lu, sText, VAR2DLOG_COMMENT & ") <") = 0 Then
'                sText = Mid(sText, 1, lu)
'            End If
'        End If
'        '********* 0.9.9.7 - end *************************************************************************************

        
'        '****************** 1.0.3.5 ************************************************************************************ Commented out on 1.1.2.6
'        'Added a check if two variables are being used in a single limit line, will now only extract the one that matches the DLOG
'        'var2dlog = "A"
'        'sText = "IF A<50UA OR C>500UA THEN FAIL" 'debug
'        'sText = "IF A<50UA AND B>500UA THEN FAIL" 'debug
'
'        OR_cntr = InStr(1, sText, " OR ")
'        AND_cntr = InStr(1, sText, " AND ")
'
'        If OR_cntr > 0 And AND_cntr = 0 Then
'            temp_str1 = Mid(sText, 1, OR_cntr + Len(" OR ") - 1) ' must include OR and space after
'            temp_str2 = Mid(sText, OR_cntr, Len(sText) - OR_cntr + Len(" OR ")) ' must include OR and space before
'            temp_str1_cntr = InStr(1, temp_str1, var2dlog & ">") + InStr(1, temp_str1, var2dlog & "<") _
'                + InStr(1, temp_str1, var2dlog & " <") + InStr(1, temp_str1, var2dlog & " >") _
'                + InStr(1, temp_str1, "(" & var2dlog & ")" & "<") + InStr(1, temp_str1, "(" & var2dlog & ")" & ">") _
'                + InStr(1, temp_str1, "(" & var2dlog & ")" & " <") + InStr(1, temp_str1, "(" & var2dlog & ")" & " >") _
'                + InStr(1, temp_str1, "(" & var2dlog & " )" & " <") + InStr(1, temp_str1, "(" & var2dlog & " )" & " >") _
'                + InStr(1, temp_str1, "( " & var2dlog & ")" & "<") + InStr(1, temp_str1, "( " & var2dlog & ")" & ">") _
'                + InStr(1, temp_str1, "( " & var2dlog & " )" & "<") + InStr(1, temp_str1, "( " & var2dlog & " )" & ">")
'            temp_str2_cntr = InStr(1, temp_str2, var2dlog & ">") + InStr(1, temp_str2, var2dlog & "<") _
'                + InStr(1, temp_str2, var2dlog & " <") + InStr(1, temp_str2, var2dlog & " >") _
'                + InStr(1, temp_str2, "(" & var2dlog & ")" & "<") + InStr(1, temp_str2, "(" & var2dlog & ")" & ">") _
'                + InStr(1, temp_str2, "(" & var2dlog & ")" & " <") + InStr(1, temp_str2, "(" & var2dlog & ")" & " >") _
'                + InStr(1, temp_str2, "(" & var2dlog & " )" & " <") + InStr(1, temp_str2, "(" & var2dlog & " )" & " >") _
'                + InStr(1, temp_str2, "( " & var2dlog & ")" & "<") + InStr(1, temp_str2, "( " & var2dlog & ")" & ">") _
'                + InStr(1, temp_str2, "( " & var2dlog & " )" & "<") + InStr(1, temp_str2, "( " & var2dlog & " )" & ">")
'
'        ElseIf AND_cntr > 0 And OR_cntr = 0 Then
'            temp_str1 = Mid(sText, 1, AND_cntr + Len(" AND ") - 1) ' must include AND and space after
'            temp_str2 = Mid(sText, AND_cntr, Len(sText) - AND_cntr + Len(" AND ")) ' must include AND and space before
'            temp_str1_cntr = InStr(1, temp_str1, var2dlog & ">") + InStr(1, temp_str1, var2dlog & "<") _
'                + InStr(1, temp_str1, var2dlog & " <") + InStr(1, temp_str1, var2dlog & " >") _
'                + InStr(1, temp_str1, "(" & var2dlog & ")" & "<") + InStr(1, temp_str1, "(" & var2dlog & ")" & ">") _
'                + InStr(1, temp_str1, "(" & var2dlog & ")" & " <") + InStr(1, temp_str1, "(" & var2dlog & ")" & " >") _
'                + InStr(1, temp_str1, "(" & var2dlog & " )" & " <") + InStr(1, temp_str1, "(" & var2dlog & " )" & " >") _
'                + InStr(1, temp_str1, "( " & var2dlog & ")" & "<") + InStr(1, temp_str1, "( " & var2dlog & ")" & ">") _
'                + InStr(1, temp_str1, "( " & var2dlog & " )" & "<") + InStr(1, temp_str1, "( " & var2dlog & " )" & ">")
'            temp_str2_cntr = InStr(1, temp_str2, var2dlog & ">") + InStr(1, temp_str2, var2dlog & "<") _
'                + InStr(1, temp_str2, var2dlog & " <") + InStr(1, temp_str2, var2dlog & " >") _
'                + InStr(1, temp_str2, "(" & var2dlog & ")" & "<") + InStr(1, temp_str2, "(" & var2dlog & ")" & ">") _
'                + InStr(1, temp_str2, "(" & var2dlog & ")" & " <") + InStr(1, temp_str2, "(" & var2dlog & ")" & " >") _
'                + InStr(1, temp_str2, "(" & var2dlog & " )" & " <") + InStr(1, temp_str2, "(" & var2dlog & " )" & " >") _
'                + InStr(1, temp_str2, "( " & var2dlog & ")" & "<") + InStr(1, temp_str2, "( " & var2dlog & ")" & ">") _
'                + InStr(1, temp_str2, "( " & var2dlog & " )" & "<") + InStr(1, temp_str2, "( " & var2dlog & " )" & ">")
'        End If
'
'        If temp_str1_cntr > 0 And temp_str2_cntr = 0 Then
'            sText = temp_str1
'        ElseIf temp_str2_cntr > 0 And temp_str1_cntr = 0 Then
'            sText = temp_str2
'        End If
'        '****************** 1.0.3.5 - end ************************************************************************************
        
    End If 'if sText is not DLOG line
    
    Call Remove_Extra_Mode_Conditions(sText, sText)
    
    'remove \ REM onwards
       
'    commentpos = InStr(1, sText, "\ REM ") + InStr(1, sText, "\REM ") + InStr(1, sText, "\ REM")
'    If commentpos > 0 Then
'        sText = Mid(sText, 1, commentpos - 1)
'    End If
    
    iLenDelimiter = Len(sDelimiter)
     'Find 1st occurence of delimiter
    iPositionOfFirstDelimiter = InStr(sText, sDelimiter)

     'Find the 2nd one, starting right behind the first one
    iPositionOfSecondDelimiter = InStr(iPositionOfFirstDelimiter + iLenDelimiter, _
    sText, sDelimiter)
    
    'another error handler
    If iPositionOfFirstDelimiter = 0 And iPositionOfSecondDelimiter = 0 Then GoTo Blank
    
    'Look for 2nd occurence of "THEN"
    iPositionOfThen = InStr(iPositionOfFirstDelimiter, sText, "THEN")
    
    s = InStr(1, sText, " OR ")
    t = InStr(1, sText, " AND ")
    
    'ensure that OR/AND are positioned before THEN otherwise the sText will be considered as dual limits
    If t = 0 And s > 0 And Len(sText) > 4 And s < iPositionOfThen Then
        isDualLimits = True
        iPositionOfOr = s
    ElseIf s = 0 And t > 0 And Len(sText) > 4 And t < iPositionOfThen Then
        isDualLimits = True
        iPositionOfOr = t
    Else
        isDualLimits = False
    End If
    
    'lower limit
    If sDelimiter = "<" Then
        iPositionOfFirstDelimiter = InStr(sText, sDelimiter)
        iPositionOfSecondDelimiter = InStr(iPositionOfFirstDelimiter + iLenDelimiter, sText, " ")
    End If
    
    'upper limit
    If sDelimiter = ">" Then
        iPositionOfFirstDelimiter = InStr(sText, sDelimiter)
        iPositionOfSecondDelimiter = InStr(iPositionOfFirstDelimiter + iLenDelimiter, _
    sText, " ")
    End If
    
    If sDelimiter = "\ " Then
        'iPositionOfSecondDelimiter = Len(sText) + 1 'last char of line
        iPositionOfFirstDelimiter = InStr(sText, sDelimiter)
        iPositionOfSecondDelimiter = InStr(iPositionOfFirstDelimiter + iLenDelimiter, _
    sText, " ")
    End If
    
    If sDelimiter = "=" Then
        iPositionOfSecondDelimiter = Len(sText) + 1 'last char of line
        iPositionOfFirstDelimiter = InStr(sText, sDelimiter)
        'iPositionOfSecondDelimiter = InStr(iPositionOfFirstDelimiter + iLenDelimiter, _
    sText, " ")
    End If
    
    'for tnum
    If sDelimiter = "# " Then
        iPositionOfFirstDelimiter = InStr(sText, sDelimiter)
        iPositionOfSecondDelimiter = InStr(iPositionOfFirstDelimiter + iLenDelimiter, _
    sText, "\")
    iLenDelimiter = 1
    End If
    
     'If there are 2 occurences
    If iPositionOfFirstDelimiter > 0 And iPositionOfSecondDelimiter > 0 Then
        'Take the part of the string that's right between them
        'This routine checks where the iDelimiter is, if between OR/AND and THEN or prior OR/AND
        If isDualLimits = True And (sDelimiter = "<" Or sDelimiter = ">") Then
            If iPositionOfFirstDelimiter < iPositionOfOr Then
                Getstring = Mid(sText, iPositionOfFirstDelimiter + iLenDelimiter, _
                    iPositionOfOr - iPositionOfFirstDelimiter - iLenDelimiter)
            ElseIf iPositionOfFirstDelimiter < iPositionOfThen And iPositionOfFirstDelimiter > iPositionOfOr Then
                Getstring = Mid(sText, iPositionOfFirstDelimiter + iLenDelimiter, _
                    iPositionOfThen - iPositionOfFirstDelimiter - iLenDelimiter)
            End If
            
        ElseIf isDualLimits = False And (sDelimiter = "<" Or sDelimiter = ">") Then
            Getstring = Mid(sText, iPositionOfFirstDelimiter + iLenDelimiter, _
                iPositionOfThen - iPositionOfFirstDelimiter - iLenDelimiter)

        Else
ErrorHandler: ' default
            Getstring = Mid(sText, iPositionOfFirstDelimiter + iLenDelimiter, _
                iPositionOfSecondDelimiter - iPositionOfFirstDelimiter - iLenDelimiter)
        End If 'if dual limits
    Else
Blank:
        Getstring = ""
    End If
    
    'Remove limit strings that has only one ")" or "(" only if it is a limit line
    If Getstring <> "" And InStr(1, sText, "DLOG ") = 0 Then
        s = InStr(1, Getstring, ")")
        t = InStr(1, Getstring, "(")
        If s > 0 And t = 0 Then
            Getstring = Replace(Getstring, ")", "")
        ElseIf s = 0 And t > 0 Then
            Getstring = Replace(Getstring, "(", "")
        End If
        
        wu = InStr(1, Getstring, ">")
        If wu = 1 Then
            Getstring = Mid(Getstring, wu + 1, Len(Getstring))
        End If
        
        'Removes an error when "=" is left after extracting from <=
        equals_GT_LT = InStr(1, Getstring, "=")
        If equals_GT_LT = 1 Then
            Getstring = Mid(Getstring, equals_GT_LT + 1, Len(Getstring))
        End If
        
    End If
    
End Function

Public Function Strip(ByVal x As String, LeaveNums As Boolean) As Variant

    Dim y As String, z As String, n As Long, s As Integer
    
    's = InStr(1, x, "/") + InStr(1, x, "(") + InStr(1, x, ")") + InStr(1, x, "+")
    s = InStr(1, x, "(") + InStr(1, x, ")") + InStr(1, x, "+")
    If s = 0 And Not (x Like "[A-Za-z]#") And Not (x Like "[A-Za-z]#-???") And _
                Not (x Like "[A-Za-z]#-????") And Not (x Like "[A-Za-z]#-?????") Then
        For n = 1 To Len(x)
            y = Mid(x, n, 1)
            If LeaveNums = False Then
                If y Like "[A-Za-z%/]" Then z = z & y 'False keeps Letters and spaces only
            Else
                If y Like "[-0-9.]" Then z = z & y 'True keeps Numbers and decimal points
            End If
        Next n
        Strip = Trim(z)
    Else
        Strip = ""
    End If
    
End Function

Public Function Strip2(ByVal x As String, LeaveNums As Boolean) As Variant

    Dim y As String, z As String, n As Long, s As Integer
        For n = 1 To Len(x)
            y = Mid(x, n, 1)
            If LeaveNums = False Then
                If y Like "[A-Za-z%/()*]" Then z = z & y 'False keeps Letters and spaces only
            Else
                If y Like "[-0-9.]" Then z = z & y 'True keeps Numbers and decimal points
            End If
        Next n
        Strip2 = Trim(z)
        
End Function

Public Function CreateSheet(filename As String)

    Dim ws As Worksheet
    Dim rng As range
    
    With ThisWorkbook
        Set ws = .Sheets.Add(after:=.Sheets(.Sheets.count))
        ws.Name = filename
    End With

    Set ws = ActiveSheet
    Set rng = ws.range("C10")
   
End Function

'EXTRACT LIMITS THAT ARE ASSIGNED WITH VARIABLES AND PUT THEM ALL IN AN ARRAY FOR LOOK UP LATER

Public Function Extract_Lim_Vars(ByVal strline As Variant)

    Dim h As Long
    Dim y As String
    Dim k As String
    Dim x As Long
    Dim w As String
    Dim v As String
    Dim Line As Variant
    Dim arr_x As Integer
    
    Dim j As String
    Dim o As String
    Dim m As String
    Dim u As String, p As String
    
    If FIND_VAR_LIMS_MATCH = False Then '1.0.7.6
        Exit Function
    End If
    
    arr_x = 0
    LIM_VARS_INDEX = 0
    'For x = 0 To UBound(strline)
    
    '    Line = Trim(strline(x))
        'strline = "S1<V(1)-A(17)"
        ' Search the line if it is not blank.
        If strline <> "" Then
                   
            For h = 1 To Len(strline)
            k = Mid(strline, h, 2)
            w = Mid(strline, h, 3) '1.0.4.7
            y = Mid(strline, h, 4)
            j = Mid(strline, h, 5)
            o = Mid(strline, h, 6)
            m = Mid(strline, h, 7)
            v = Mid(strline, h, 8)
                
                '           S(22,11)                    S(222,1)            X1(1234)
                If v Like "[A-Z](##,##)" Or v Like "[A-Z](###,#)" Or v Like "[A-Z]#(####)" Then
                
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = v
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
            
                '           A16(12)                     A1(100)                 S(22,1)                     S(2,11)                     X(1234)
                ElseIf m Like "[A-Za-z]##(##)" Or m Like "[A-Za-z]#(###)" Or m Like "[A-Z](##,#)" Or m Like "[A-Z](#,##)" Or m Like "[A-Z](####)" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = m
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
            
                '           A16(1)                          A6(10)                      A(100)                  S(2,1)
                ElseIf o Like "[A-Za-z]#([0-9])" Or o Like "[A-Za-z]#(##)" Or o Like "[A-Za-z](###)" Or o Like "[A-Z](#,#)" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = o
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
    
                '           A(1)                        A(12)                      A1                   A12                 A6(1)
                ElseIf j Like "[A-Za-z]([0-9])" Or j Like "[A-Za-z](##)" Or j Like "[A-Za-z]#" Or j Like "[A-Za-z]##" Or j Like "[A-Za-z]#(#)" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = j
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
                
                '                 A(1)                        A(12)                      A1                   A12
                ElseIf y Like "[A-Za-z]([0-9])" Or y Like "[A-Za-z](##)" Or y Like "[A-Za-z]#" Or y Like "[A-Za-z]##" Then
                    'Rng.Offset(h, 10).Value = Line
                    'MsgBox "string found", vbExclamation
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = y
                    'j = GetString(Line, "\ ")
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
                     
                '1.0.4.7
                ElseIf w Like "([A-Z]/" Or w Like "([A-Z][*]" Or w Like "([A-Z]-" Or w Like "([A-Z]+" Or w Like "+[A-Z])" _
                    Or w Like "-[A-Z])" Or w Like "[*][A-Z])" Or w Like "/[A-Z])" Or w Like "+[A-Z]+" Or w Like "+[A-Z]-" _
                    Or w Like "+[A-Z]/" Or w Like "+[A-Z][*]" Or w Like "-[A-Z]+" Or w Like "-[A-Z]-" Or w Like "-[A-Z][*]" _
                    Or w Like "-[A-Z]/" Or w Like "[*][A-Z]+" Or w Like "[*][A-Z]-" Or w Like "[*][A-Z]/" Or w Like "[*][A-Z][*]" _
                    Or w Like "/[A-Z]+" Or w Like "/[A-Z]-" Or w Like "/[A-Z]/" Or w Like "/[A-Z][*]" Or w Like "([A-Z])" Then
                    
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = Mid(w, 2, 1)
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
                
                '               A(1)                        A(12)                      A1                   A12
                ElseIf k Like "[A-Za-z]([0-9])" Or k Like "[A-Za-z](##)" Or k Like "[A-Za-z]#" Or k Like "[A-Za-z]##" Then
                    ReDim Preserve Lim_Vars(arr_x) 'resize array dynamically
                    Lim_Vars(arr_x) = k
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
                End If
            
            Next h
            
            'added 1.0.1.1 - support for single letter lim var, limited to single character strline (e.g. T)
            If Len(strline) = 1 And strline Like "[A-Za-z]" Then
                ReDim Preserve Lim_Vars(arr_x)
                Lim_Vars(arr_x) = strline
                arr_x = arr_x + 1
                LIM_VARS_INDEX = arr_x
            End If
            
            'added 1.0.2.4 - support for single letter lim var, limited to single character strline (e.g. -S)
            If Len(strline) = 2 And strline Like "-[A-Za-z]" Then
                ReDim Preserve Lim_Vars(arr_x)
                Lim_Vars(arr_x) = Replace(strline, "-", "")
                arr_x = arr_x + 1
                LIM_VARS_INDEX = arr_x
            End If
            
            ' if limit is like 'T+E' or 'T/E' or 'T*E' or 'T-E'
            If Len(strline) = 3 And (strline Like "[A-Z]+[A-Z]" Or strline Like "[A-Z]-[A-Z]" Or strline Like "[A-Z]/[A-Z]" _
                Or strline Like "[A-Z][*][A-Z]") Then
                'get the 1st Letter
                ReDim Preserve Lim_Vars(arr_x)
                Lim_Vars(arr_x) = Mid(strline, 1, 1)
                arr_x = arr_x + 1

                'get the 2nd Letter
                ReDim Preserve Lim_Vars(arr_x)
                Lim_Vars(arr_x) = Mid(strline, 3, 1)
                arr_x = arr_x + 1

                LIM_VARS_INDEX = arr_x
            End If '1.0.1.1
            
            ' if limit is like '(T+E)' or '(T/E)' or '(T*E)' or '(T-E)'
            If Len(strline) = 5 And (strline Like "([A-Z]+[A-Z])" Or strline Like "([A-Z]-[A-Z])" Or strline Like "([A-Z]/[A-Z])" _
                Or strline Like "[A-Z][*][A-Z]") Then
                'get the 1st Letter
                ReDim Preserve Lim_Vars(arr_x)
                Lim_Vars(arr_x) = Mid(strline, 2, 1)
                arr_x = arr_x + 1
                
                'get the 2nd Letter
                ReDim Preserve Lim_Vars(arr_x)
                Lim_Vars(arr_x) = Mid(strline, 4, 1)
                arr_x = arr_x + 1
                
                LIM_VARS_INDEX = arr_x
            End If '1.0.1.1
            
            u = Mid(strline, 1, 2)
            If u Like "[A-Z]+" Or u Like "[A-Z]-" Or u Like "[A-Z][*]" Or u Like "[A-Z]/" Then
                'get the only Letter
                p = Mid(strline, 1, 1)
                If p <> "V" And p <> "A" And p <> "S" Then
                    ReDim Preserve Lim_Vars(arr_x)
                    Lim_Vars(arr_x) = p
                    arr_x = arr_x + 1
                    LIM_VARS_INDEX = arr_x
                End If
            End If
            
            'if limit like 1-B
            If Len(strline) >= 3 Then
                u = Mid(strline, Len(strline) - 1, 2)
                If u Like "+[A-Z]" Or u Like "-[A-Z]" Or u Like "[*][A-Z]" Then 'Or u Like "/[A-Z]" Then
                    p = Mid(strline, Len(strline), 1)
                    If p <> "V" And p <> "A" And p <> "S" Then
                        ReDim Preserve Lim_Vars(arr_x)
                        Lim_Vars(arr_x) = p
                        arr_x = arr_x + 1
                        LIM_VARS_INDEX = arr_x
                    End If
                End If
            End If
            
        End If
    
    'Next x
    '*******************************************
    'For x = 0 To array_elements - 1
    '    Lim_Vars2(x) = Lim_Vars(x)
    'Next x
    If LIM_VARS_INDEX <> 0 Then
        Lim_Vars2 = RemoveDupesColl(Lim_Vars)
    End If

End Function

'Checks if the limits are inside a variable
Public Function Lims_Check(ByVal strline As Variant)

    Dim h As Long
    Dim y As String
    Dim Line As Variant
    Dim j As String
     
    ' Search the line if it is not blank.
    If strline <> "" Then
               
        For h = 1 To Len(strline)
        y = Mid(strline, h, 5)
        j = Mid(strline, h, 4)
        If j Like "[A-Za-z]([0-9])" Or y Like "[A-Za-z](##)" Then
            Lims_Check = True
            GoTo Ch_End
        Else: Lims_Check = False
        End If
 
        Next h
Ch_End:
    End If


'*******************************************

End Function

Public Function Get_LineNum(ByVal strline As String) As String
'all lines has their own line numbers
'just find the first group of strings prior space " "
    Dim s As Integer
    
    If strline <> "" Then 'ensure that the line contains something
    
    strline = Trim(strline)
    
    s = InStr(1, strline, " ")
        If s > 0 Then
            Get_LineNum = Mid(strline, 1, s - 1) 'digits - the space " "
        Else
            Get_LineNum = ""
        End If
    End If

End Function

Public Function Get_Tnum(ByVal strline As String) As String

    Dim t As Integer
    Dim s As Integer
    
    If strline <> "" Then 'ensure that the line contains something
    
    t = InStr(1, strline, "TEST # ") + 7
    s = InStr(t + 7, strline, " ")
    
        If t > 0 And s > t Then
            Get_Tnum = Mid(strline, t, s - 1) 'digits - the space " "
            CONTAINS_TNUM = True
        Else
            Get_Tnum = ""
            CONTAINS_TNUM = False
        End If
    End If
        
    Get_Tnum = Strip(Get_Tnum, True)
    
End Function

'search variable values from current line goind back to start
Public Function Search_Limits_Vars(ByVal limit_str As String, ByVal lines As Variant, ByVal linenum As Long, ByVal ul As Boolean, ByVal ll As Boolean)

    Dim s As Integer, t As Integer, j As Integer, l As Integer, n As Integer, comment As String, marked As String
    Dim i As Integer, m As Integer, h As Integer, line_num1 As String, lim_var1 As String, counter As Integer
    Dim search_line As String, search_start As Long, search_stop As Long, increment As Double, log_number As Integer
    Dim key As String, lim_var_sub As String, var_cntr As Integer, lim_var_sub1 As String 'lim_var As String
    Dim line_num As String, str As String, lim_var_sub_0 As String, ext_key As String, lim_var_sub_0_1 As String, mi As Integer
    Dim found As Boolean, temp As String, search_all_counter As Integer, parenthesis_1 As Integer, parenthesis_2 As Integer
    Dim loaded_sub_search As Boolean, limits_array_search As Boolean
    
    If FIND_VAR_LIMS_MATCH = False Then '1.0.7.6
        LTL_Val1 = ""
        UTL_Val1 = ""
        LTL_Val = ""
        UTL_Val = ""
        LEVEL2_SUB_EN = False
        LEVEL3_SUB_EN = False
        Exit Function
    End If
    
    'Clear previous contents
    If ll = True Then
        COMMENTS_LL = ""
    End If
    If ul = True Then
        COMMENTS_UL = ""
    End If
    
    comment = "Some formulas contain variables that resemble a cell" & Chr(10) & " address, i.e. A1, and Excel may substitute the value from that address."
        
    'added 1.0.4.3 - tnum used as array index
    If ll = True Then
        If InStr(1, LTL, "TNUM ") > 0 Then
            LTL = Replace(LTL, "TNUM ", TNUM_1ST)
        End If
        
        If InStr(1, LTL, "TNUM") > 0 Then
            LTL = Replace(LTL, "TNUM", TNUM_1ST)
        End If
        
        If InStr(1, LTL_Val, "TNUM ") > 0 Then
            LTL_Val = Replace(LTL_Val, "TNUM ", TNUM_1ST)
        End If
        
        If InStr(1, LTL_Val, "TNUM") > 0 Then
            LTL_Val = Replace(LTL_Val, "TNUM", TNUM_1ST)
        End If
        
        If InStr(1, LTL, "))") > 0 Then '1.0.4.4
            parenthesis_2 = 0
            parenthesis_1 = InStr(1, LTL, "(")
            If parenthesis_1 > 0 Then
                parenthesis_2 = InStr(parenthesis_1 + 1, LTL, "(")
            End If
            If parenthesis_2 = 0 Then ' if only 1 '(' found
                LTL = Replace(LTL, "))", ")")
            End If
        End If
        
    End If
    
    'added 1.0.4.3 - tnum used as array index
    If ul = True Then
        If InStr(1, UTL, "TNUM ") > 0 Then
            UTL = Replace(UTL, "TNUM ", TNUM_1ST)
        End If
        
        If InStr(1, UTL, "TNUM") > 0 Then
            UTL = Replace(UTL, "TNUM", TNUM_1ST)
        End If
        
        If InStr(1, UTL_Val, "TNUM ") > 0 Then
            UTL_Val = Replace(UTL_Val, "TNUM ", TNUM_1ST)
        End If
        
        If InStr(1, UTL_Val, "TNUM") > 0 Then
            UTL_Val = Replace(UTL_Val, "TNUM", TNUM_1ST)
        End If
        
        If InStr(1, UTL, "))") > 0 Then '1.0.4.4
            parenthesis_2 = 0
            parenthesis_1 = InStr(1, UTL, "(")
            If parenthesis_1 > 0 Then
                parenthesis_2 = InStr(parenthesis_1 + 1, UTL, "(")
            End If
            If parenthesis_2 = 0 Then ' if only 1 '(' found
                UTL = Replace(UTL, "))", ")")
            End If
        End If
        
    End If
    
    'added 1.0.4.3 - tnum used as array index
    If InStr(1, limit_str, "TNUM ") > 0 Then
        limit_str = Replace(limit_str, "TNUM ", TNUM_1ST)
    End If
    
    If InStr(1, limit_str, "TNUM") > 0 Then
        limit_str = Replace(limit_str, "TNUM", TNUM_1ST)
    End If
    
    lim_var = ""
    lim_var_sub = ""
    lim_var_sub1 = ""
    lim_var_sub_0 = ""
    var_cntr = 0
    search_all_counter = 0
    
    If ll = True Then
        LTL_Val1 = ""
        LTL_unit1 = ""
        LTL_note = ""
    End If
    If ul = True Then
        UTL_Val1 = ""
        UTL_unit1 = ""
        UTL_note = ""
    End If
    
    'If (InStr(1, Limit_Str, "(") + InStr(1, Limit_Str, ")")) > 0 Or Limit_Str Like "[A-Za-z]#" _
            Or Limit_Str Like "[A-Za-z]##" Or Limit_Str Like "[A-Za-z]#-????" Or Limit_Str Like "[A-Za-z]#-???" Or Limit_Str Like "[A-Za-z]#-?????" _
            Or Limit_Str Like "[A-Za-z]#+????" Or Limit_Str Like "[A-Za-z]#+???" Or Limit_Str Like "[A-Za-z]#+?????" _
            Or Limit_Str Like "[A-Za-z]#/????" Or Limit_Str Like "[A-Za-z]#/???" Or Limit_Str Like "[A-Za-z]#/?????" _
            Or Limit_Str Like "[A-Za-z]#*????" Or Limit_Str Like "[A-Za-z]#*???" Or Limit_Str Like "[A-Za-z]#*?????" _
            Or Limit_Str Like "-[A-Za-z]#" Or Limit_Str Like "-[A-Za-z]##" _
            Then
RESEARCH:

    Extract_Lim_Vars (limit_str)
    
    If LIM_VARS_INDEX <> 0 Then
        
        EQ_SUB_UL = ""
        EQ_SUB_LL = ""
        LIM_VAR2 = "" 'comment not array
        
        For i = 0 To UBound(Lim_Vars2)
            
            'Update title caption when searching for a variable value
            'parser_main.output_frame.Caption = "Logs - [Searching for variable " & Chr(34) & Lim_Vars2(i) & Chr(34) & "...]"
            'DoEvents
                
            ' still looking for the bug
            counter = 0
            log_number = 0
            var_cntr = 0
            found = False
        
            If SEARCH_DIRECTION = "Up" Then
                search_start = linenum
                search_stop = LBound(lines)
                increment = -1
            ElseIf SEARCH_DIRECTION = "Down" Then
                search_start = linenum
                search_stop = UBound(lines)
                increment = 1
            ElseIf SEARCH_DIRECTION = "Full" Then
'                search_start = LBound(lines)
'                search_stop = UBound(lines)
'                increment = 1
                'just search up 1st then if not found search down
                search_start = linenum
                search_stop = LBound(lines)
                increment = -1
                SEARCH_UP = True '1.1.8.0
                SEARCH_DOWN = False '1.1.8.0
                If search_all_counter = 1 Then ' counter=1 ensures that it will only loop one more time in the other direction 1.0.1.7
                    search_start = linenum ' UBound(lines)
                    search_stop = UBound(lines) 'linenum
                    increment = 1
                    SEARCH_UP = False '1.1.8.0
                    SEARCH_DOWN = True '1.1.8.0
                End If
            End If
            
            'Search loop
                For m = search_start To search_stop Step increment
                    'Detect if the entire line is commented out
                    'Do not bother if the line is a comment to save time
                    search_line = Trim(lines(m))
                    's = InStr(1, search_line, " REM") 'position 10 + 3 chars
                    't = InStr(1, Line, "\")
                    
                    '1.1.2.7 - No need to process the line if it does not have "=" in it.
                    If InStr(1, search_line, "=") = 0 And InStr(1, search_line, " INTO ") = 0 And IsVarArrayEmpty(Limit_Array) = True _
                        And IsVarArrayEmpty(LOADED_SUBS) = True Then GoTo NEXT_LINE1:
                    
                    '1.1.2.7
                    Call Reduce_Spaces(search_line, search_line)
                    
                    'search_line = " 22170    A(5)=2UA \ A(6)=13.8UA \ REM ICC @1.4V, OUTS OFF
                    
                    'clear array contents for every line prior checking for REM
                    
                    'Call Mode_Filter(search_line, search_line) ' removes unwanted MODES
                    
                    'remove MODE<, MODE> and MODE<> from lines so that it will not be detected as limits
                    'Call Remove_Extra_Mode_Conditions(search_line, search_line)
                    
                    For j = 0 To UBound(VALID_STR)
                        VALID_STR(j) = ""
                    Next j
        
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
                    
                    REM_Check (search_line) ' assign values to VALID_STR#1#2#3
                    line_num = Get_LineNum(search_line)
                    
                    'Skip variable substitution when linenum is marked/filtered SUBlines '2/28/19
                    marked = line_num
                    
                    If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
                        For mi = 0 To UBound(FILTERED_TNUMS)
                            If marked <> "" Then
                                If FILTERED_TNUMS(mi) = marked Then
                                    'Skip
                                    GoTo NEXT_LINE1
                                End If
                            End If
                        Next mi
                    End If
                    
                    '1.1.2.9 - search from the formatted limits array
                    If m = search_stop And IsVarArrayEmpty(Limit_Array) = False Then
                        ReDim Preserve VALID_STR(UBound(Limit_Array))
                        For j = 0 To UBound(Limit_Array)
                            VALID_STR(j) = Limit_Array(j)
                        Next j
                        line_num = "#"
                        limits_array_search = True
                    Else
                        limits_array_search = False
                    End If
                    
                    '1.1.4.0 - search from loaded subs only when the direction is going down
                    'search_stop will be the lbound (index=0) since initial direction on full is upwards before going down
                    If m = LBound(lines) And IsVarArrayEmpty(LOADED_SUBS) = False Then
                        ReDim Preserve VALID_STR(UBound(LOADED_SUBS))
                        For j = 0 To UBound(LOADED_SUBS)
                            VALID_STR(j) = LOADED_SUBS(j)
                        Next j
                        loaded_sub_search = True
                    Else
                        loaded_sub_search = False
                    End If
                    
                    For j = 0 To UBound(VALID_STR)
                    
                        'Added DoEvents so that when the program is long, it does not appear hangging
                        DoEvents
                    
                        '1.1.2.7 - moved here per valid_str instead of filtering the entire line
                        Call Mode_Filter(VALID_STR(j), VALID_STR(j))
                    
                        If VALID_STR(j) <> "" Then
                        
                            If loaded_sub_search Or limits_array_search Then line_num = Get_LineNum(VALID_STR(j))
                        
                            If Lim_Vars2(i) <> "" Then
                                                       
                                'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                                '                    & " - Searching for value of " & Chr(34) & Lim_Vars2(i) & Chr(34)
                                'DoEvents
                            
                                'terminate loop if the variable value is from metrimax measurement - 1.0.4.4
                                If increment < 0 Then
                                    If InStr(1, VALID_STR(j), "MEASURE MM INTO " & Lim_Vars2(i)) > 0 Or InStr(1, VALID_STR(j), "MEASURE COUNTER INTO " & Lim_Vars2(i)) > 0 _
                                        Or InStr(1, VALID_STR(j), "MEASURE MM SLOW AVERAGE INTO " & Lim_Vars2(i)) > 0 Then
                                        If ll = True Then
                                            COMMENTS_LL = COMMENTS_LL + "[(Line:" + line_num + "), " + Lim_Vars2(i) + " is derived from measurement]   "
                                        Else
                                            COMMENTS_UL = COMMENTS_UL + "[(Line:" + line_num + "), " + Lim_Vars2(i) + " is derived from measurement]   "
                                        End If
                                        GoTo EXIT_LOOP
                                    End If
                                End If
                            
                                key = Trim(Lim_Vars2(i)) & "="
                                s = InStr(1, VALID_STR(j), key)
                                'if key not found try:
                                If s = 0 Then
                                    key = Trim(Lim_Vars2(i)) & " =" 'TE might had included a space
                                    s = InStr(1, VALID_STR(j), key)
                                End If
                                
                                '1.1.2.9 - removed as the Reduce_Spaces was already introduced.
                                'If s = 0 Then
                                '    key = Trim(Lim_Vars2(i)) & "  =" 'TE might had included 2 spaces
                                '    s = InStr(1, VALID_STR(j), key)
                                'End If
                                
                                'If s = 0 Then
                                '    key = Trim(Lim_Vars2(i)) & "   =" 'TE might had included 3 spaces
                                '    s = InStr(1, VALID_STR(j), key)
                                'End If
                                
                                'VALID_STR(j) = "IF MODE2=2 THEN IF D>2.75UA AND D<8.25UA THEN GO TO 4065"
                                
                                l = InStr(1, VALID_STR(j), "MODE") 'removes an error wherein E1 variable is found on MODE1
                                If l > 0 And (Lim_Vars2(i) = "E1" Or Lim_Vars2(i) = "E2" Or Lim_Vars2(i) = "E3" Or Lim_Vars2(i) = "E4") Then
                                    For n = 1 To Len(VALID_STR(j))
                                        If Len(VALID_STR(j)) >= 6 Then
                                            str = Mid(VALID_STR(j), n, 6)
                                            If str Like "MODE#=" _
                                                And InStr(1, VALID_STR(j), " E1") = 0 And InStr(1, VALID_STR(j), "/E1") = 0 _
                                                And InStr(1, VALID_STR(j), "+E1") = 0 And InStr(1, VALID_STR(j), "-E1") = 0 _
                                                And InStr(1, VALID_STR(j), "*E1") = 0 _
                                                And InStr(1, VALID_STR(j), " E2") = 0 And InStr(1, VALID_STR(j), "/E2") = 0 _
                                                And InStr(1, VALID_STR(j), "+E2") = 0 And InStr(1, VALID_STR(j), "-E2") = 0 _
                                                And InStr(1, VALID_STR(j), "*E2") = 0 _
                                                And InStr(1, VALID_STR(j), " E3") = 0 And InStr(1, VALID_STR(j), "/E3") = 0 _
                                                And InStr(1, VALID_STR(j), "+E3") = 0 And InStr(1, VALID_STR(j), "-E3") = 0 _
                                                And InStr(1, VALID_STR(j), "*E3") = 0 _
                                                And InStr(1, VALID_STR(j), " E4") = 0 And InStr(1, VALID_STR(j), "/E4") = 0 _
                                                And InStr(1, VALID_STR(j), "+E4") = 0 And InStr(1, VALID_STR(j), "-E4") = 0 _
                                                And InStr(1, VALID_STR(j), "*E4") = 0 Then
                                                'GoTo NEXT_LINE1
                                                s = 0 'skip this search line
                                            End If
                                        End If
                                    Next n
                                End If
                                
                                ' 0.9.9.9 (3/8/19) added check to ensure that the variable value is not inside a IF-THEN condition
                                ' 0.9.9.9 (3/8/19) added check to ensure that the variable value is not inside a FOR-TO LOOP condition
                                ' 1.0.3.8 (4/1719) added check to ensure that the variable is not inside double quotes/DLOG
                                If s > 0 And InStr(1, VALID_STR(j), "IF ") < s And Not (InStr(1, VALID_STR(j), " THEN") > s) _
                                    And InStr(1, VALID_STR(j), " FOR ") < s And Not (InStr(1, VALID_STR(j), " TO ") > s) _
                                    And InStr(1, VALID_STR(j), " DLOG ") = 0 Then 'variable was found
                                    
                                    var_cntr = var_cntr + 1
                                    
                                    'store line index so that this would be next line to start searching for the 2nd level subs
                                    If SEARCH_UP = True And ul = True And m > 1 And var_cntr = Nth Then UL_PREV_INDEX = m - 1
                                    If SEARCH_UP = True And ll = True And m > 1 And var_cntr = Nth Then LL_PREV_INDEX = m - 1
                                    If SEARCH_DOWN = True And ul = True And m < UBound(lines) Then UL_PREV_INDEX = m + 1
                                    If SEARCH_DOWN = True And ll = True And m < UBound(lines) Then LL_PREV_INDEX = m + 1
                                    
                                    'line_num = Get_LineNum(search_line)
                                    lim_var = Mid(VALID_STR(j), s, Len(VALID_STR(j)))
                                    t = InStr(1, lim_var, "THEN") 'removes an error when there is an "Ex=n THEN" before the lim var
                                    If t > 0 And t < Len(lim_var) Then
                                        lim_var = Trim(Mid(lim_var, t + 4, Len(lim_var) - t - 4))
                                    End If
                                    
                                    If ul = True Then
                                        If INCLD_LINENUM = True Then
                                            COMMENTS_UL = COMMENTS_UL + "[(Line:" + line_num + "), " + lim_var + "]   "
                                        Else
                                            'Call Remove_Var_Strings(lim_var, key, lim_var)
                                            COMMENTS_UL = COMMENTS_UL + "[" + lim_var + "]   "
                                        End If
                                    ElseIf ll = True Then
                                        If INCLD_LINENUM = True Then
                                            COMMENTS_LL = COMMENTS_LL + "[(Line:" + line_num + "), " + lim_var + "]   "
                                        Else
                                            'Call Remove_Var_Strings(lim_var, key, lim_var)
                                            COMMENTS_LL = COMMENTS_LL + "[" + lim_var + "]   "
                                        End If
                                    End If
                                    'looking on how to exit the search loop
                                    If STOP_WHEN_FOUND = True Then
                                        'h = 1
                                        'If InStr(1, VALID_STR(j), "IF") = 0 And InStr(1, VALID_STR(j), "THEN") = 0 Or m = 1 Then
                                        '    h = 0
                                        '    GoTo EXIT_LOOP
                                        'End If
                                        
'                                        'Skip variable substitution when linenum is marked/filtered SUBlines '2/28/19
'                                        marked = Trim(Get_LineNum(Trim(search_line)))
'                                        For mi = 0 To UBound(FILTERED_TNUMS)
'                                            If marked <> "" Then
'                                                If FILTERED_TNUMS(mi) = marked Then
'                                                    'Skip
'                                                    GoTo NEXT_LINE1
'                                                End If
'                                            End If
'                                        Next mi
                                        
 'if units match only
                                        ' this is where the bug is - to compare units the numerical part is removed _
                                            if the variable content is another formula i.e. T-E then TE is left, which will _
                                            make the statement below false and will not increment the log_counter. added check if the _
                                            the sub value contains numeric value if the letters are stripped
                                        If SUB_MATCH_UNITS = True Then 'Should count only when matched
                                            ' will need to use a counter to match Nth
                                            lim_var_sub = Replace(lim_var, key, "")
                                            temp = CStr(Evaluate(Remove_units(lim_var_sub))) 'bug found: when evaluating B4*1.0173, it returns a valid number because B4 is treated as a cell address - fixed on 1.1.4.0
                                            If Compare_Units(UNIT2DLOG, Strip(lim_var_sub, False)) = True Or IsNumeric(temp) = False Or Check_Lines4Vars(lim_var_sub) = True Then
                                                counter = counter + 1
                                                log_number = counter 'counts only when units match
                                            End If
                                        Else
                                            log_number = var_cntr 'does not care if units does not match
                                        End If
'replace 1st variable
                                        If log_number = Nth And i = 0 And found = False Then
                                        
                                            found = True 'need to add this as when the counter does not increment
                                                        'the Val1 variable is overwritten by the next find
                                            If ul = True Then
                                                lim_var_sub = "(" & Replace(lim_var, key, "") & ")" 'remove "A1=",  added () to avoid multiplication/division of part of the var_sub only.
                                                'lim_var_sub_0 = Strip(lim_var_sub, True)
                                                lim_var_sub = Convert_Units(lim_var_sub, UNIT2DLOG)
                                                lim_var_sub_0 = Remove_units(lim_var_sub) 'Remove units but retain values and operators
                                                If lim_var_sub_0 <> "" Then
                                                    UTL_note = "UL=" & Replace(Replace(UTL, Lim_Vars2(i), Replace(lim_var, key, "")), " ", "") & Chr(10) & _
                                                                "[Line#" & line_num & ": " & lim_var & "]" & Chr(10) & "Variable Nth Instance Used For Search: " & Nth & Chr(10) & "NOTE: " & comment
                                                    EQ_SUB_UL = Replace(UTL, Lim_Vars2(i), lim_var_sub_0)
                                                    'UTL_Val1 = (Remove_units(Replace(UTL, Lim_Vars2(i), lim_var_sub_0)))
                                                    UTL_Val1 = Convert_Units((Replace(UTL, Lim_Vars2(i), lim_var_sub_0)), UNIT2DLOG)
                                                    UTL_Val1 = Remove_units(UTL_Val1)
                                                    If Strip2(UTL_Val1, False) = "" Then
                                                        UTL_Val1 = "=" & UTL_Val1
                                                    Else
                                                        'UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                        UTL_Val1 = CStr(Evaluate(Convert_Units(Replace(Replace(UTL, Lim_Vars2(i), Replace(lim_var, key, "")), " ", ""), UNIT2DLOG)))
                                                        If InStr(1, UTL_Val1, "Error") > 0 Or Check4CellAdd(EQ_SUB_UL) = True Then
                                                            UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                            If SUB_MATCH_UNITS = False Then
                                                                UTL_Val1 = Remove_units(UTL_Val1)
                                                                UTL_Val1 = CStr(Evaluate(Replace(UTL_Val1, "'=", "=")))
                                                                If InStr(1, UTL_Val1, "Error") Or UTL_Val1 = "0" Then UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                            End If
                                                        End If
                                                    End If
                                                    LIM_VAR2 = "[Line#" & line_num & ": " & lim_var & "] "
                                                    'UTL_Val1 = (Remove_units(Replace(UTL, Lim_Vars2(i), lim_var_sub_0)))
                                                Else
                                                    UTL_Val1 = ""
                                                    UTL_note = ""
                                                End If
                                                'UTL_unit1 = Strip(lim_var_sub, False)
                                                UTL_unit1 = UNIT2DLOG
                                            End If
                                            If ll = True Then
                                                lim_var_sub = "(" & Replace(lim_var, key, "") & ")" 'remove "A1=",  added () to avoid multiplication/division of part of the var_sub only.
                                                'lim_var_sub_0 = Strip(lim_var_sub, True)
                                                lim_var_sub = Convert_Units(lim_var_sub, UNIT2DLOG)
                                                lim_var_sub_0 = Remove_units(lim_var_sub) 'Remove units but retain values and operators
                                                If lim_var_sub_0 <> "" Then
                                                    LTL_note = "LL=" & Replace(Replace(LTL, Lim_Vars2(i), Replace(lim_var, key, "")), " ", "") & Chr(10) & _
                                                                "[Line#" & line_num & ": " & lim_var & "]" & Chr(10) & "Variable Nth Instance Used For Search: " & Nth & Chr(10) & "NOTE: " & comment
                                                    EQ_SUB_LL = Replace(LTL, Lim_Vars2(i), lim_var_sub_0)
                                                    'LTL_Val1 = (Remove_units(Replace(LTL, Lim_Vars2(i), lim_var_sub_0)))
                                                    LTL_Val1 = Convert_Units((Replace(LTL, Lim_Vars2(i), lim_var_sub_0)), UNIT2DLOG)
                                                    LTL_Val1 = Remove_units(LTL_Val1)
                                                    If Strip2(LTL_Val1, False) = "" Then
                                                        LTL_Val1 = "=" & LTL_Val1
                                                    Else
                                                        'LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                        LTL_Val1 = CStr(Evaluate(Convert_Units(Replace(Replace(LTL, Lim_Vars2(i), Replace(lim_var, key, "")), " ", ""), UNIT2DLOG)))
                                                        If InStr(1, LTL_Val1, "Error") > 0 Or Check4CellAdd(EQ_SUB_LL) = True Then
                                                            LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                            If SUB_MATCH_UNITS = False Then
                                                                LTL_Val1 = Remove_units(LTL_Val1)
                                                                LTL_Val1 = CStr(Evaluate(Replace(LTL_Val1, "'=", "=")))
                                                                If InStr(1, LTL_Val1, "Error") Or LTL_Val1 = "0" Then LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                            End If
                                                        End If
                                                    End If
                                                    LIM_VAR2 = "[Line#" & line_num & ": " & lim_var & "] "
                                                    'LTL_Val1 = (Remove_units(Replace(LTL, Lim_Vars2(i), lim_var_sub_0)))
                                                Else
                                                    LTL_Val1 = ""
                                                    LTL_note = ""
                                                End If
                                                'LTL_unit1 = Strip(lim_var_sub, False)
                                                LTL_unit1 = UNIT2DLOG
                                            End If
                                        End If

'replace 2nd variable
                                        If log_number = Nth And i > 0 And found = False Then
                                            found = True 'need to add this as when the counter does not increment
                                                        'the Val1 variable is overwritten by the next find
                                            If ul = True Then
                                                lim_var_sub = "(" & Replace(lim_var, key, "") & ")" 'remove "A1=",  added () to avoid multiplication/division of part of the var_sub only.
                                                lim_var_sub = Replace(EQ_SUB_UL, Lim_Vars2(i), lim_var_sub) 'remove "A1="
                                                'lim_var_sub_0 = Strip(lim_var_sub, True)
                                                lim_var_sub = Convert_Units(lim_var_sub, UNIT2DLOG)
                                                lim_var_sub_0 = Remove_units(lim_var_sub) 'Remove units but retain values and operators
                                                If lim_var_sub_0 <> "" Then
                                                    UTL_note = "UL=" & Replace(Replace(UTL, Lim_Vars2(i), Replace(lim_var, key, "")), " ", "") & Chr(10) & _
                                                                "[Line#" & line_num & ": " & lim_var & "]" & Chr(10) & "Variable Nth Instance Used For Search: " & Nth & Chr(10) & "NOTE: " & comment
                                                    EQ_SUB_UL = lim_var_sub_0
                                                    'UTL_Val1 = (Remove_units(Replace(UTL, Lim_Vars2(i), lim_var_sub_0)))
                                                    UTL_Val1 = lim_var_sub_0
                                                    If Strip2(UTL_Val1, False) = "" Then
                                                        UTL_Val1 = "=" & UTL_Val1
                                                    Else
                                                        'UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                        UTL_Val1 = CStr(Evaluate(UTL_Val1))
                                                        If InStr(1, UTL_Val1, "Error") > 0 Or Check4CellAdd(lim_var_sub_0) = True Then
                                                            UTL_Val1 = "'=" & lim_var_sub_0
                                                            If SUB_MATCH_UNITS = False Then
                                                                UTL_Val1 = Remove_units(UTL_Val1)
                                                                UTL_Val1 = CStr(Evaluate(Replace(UTL_Val1, "'=", "=")))
                                                                If InStr(1, UTL_Val1, "Error") Or UTL_Val1 = "0" Then UTL_Val1 = "'=" & lim_var_sub_0
                                                            End If
                                                        End If
                                                    End If
                                                    LIM_VAR2 = "[Line#" & line_num & ": " & lim_var & "] "
                                                    'UTL_Val1 = (Remove_units(Replace(UTL, Lim_Vars2(i), lim_var_sub_0)))
                                                Else
                                                    UTL_Val1 = ""
                                                    UTL_note = ""
                                                End If
                                                'UTL_unit1 = Strip(lim_var_sub, False)
                                                UTL_unit1 = UNIT2DLOG
                                            End If
                                            If ll = True Then
                                                lim_var_sub = "(" & Replace(lim_var, key, "") & ")" 'remove "A1=",  added () to avoid multiplication/division of part of the var_sub only.
                                                lim_var_sub = Replace(EQ_SUB_LL, Lim_Vars2(i), lim_var_sub) 'remove "A1="
                                                'lim_var_sub_0 = Strip(lim_var_sub, True)
                                                lim_var_sub = Convert_Units(lim_var_sub, UNIT2DLOG)
                                                lim_var_sub_0 = Remove_units(lim_var_sub) 'Remove units but retain values and operators
                                                If lim_var_sub_0 <> "" Then
                                                    LTL_note = "LL=" & Replace(Replace(LTL, Lim_Vars2(i), Replace(lim_var, key, "")), " ", "") & Chr(10) & _
                                                                "[Line#" & line_num & ": " & lim_var & "]" & Chr(10) & "Variable Nth Instance Used For Search: " & Nth & Chr(10) & "NOTE: " & comment
                                                    EQ_SUB_LL = lim_var_sub_0
                                                    'LTL_Val1 = (Remove_units(Replace(LTL, Lim_Vars2(i), lim_var_sub_0)))
                                                    LTL_Val1 = lim_var_sub_0
                                                    If Strip2(LTL_Val1, False) = "" Then
                                                        LTL_Val1 = "=" & LTL_Val1
                                                    Else
                                                        'LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(i), lim_var_sub), " ", "")
                                                        LTL_Val1 = CStr(Evaluate(LTL_Val1))
                                                        If InStr(1, LTL_Val1, "Error") > 0 Or Check4CellAdd(lim_var_sub_0) = True Then
                                                            LTL_Val1 = "'=" & lim_var_sub_0
                                                            If SUB_MATCH_UNITS = False Then
                                                                LTL_Val1 = Remove_units(LTL_Val1)
                                                                LTL_Val1 = CStr(Evaluate(Replace(LTL_Val1, "'=", "=")))
                                                                If InStr(1, LTL_Val1, "Error") Or LTL_Val1 = "0" Then LTL_Val1 = "'=" & lim_var_sub_0
                                                            End If
                                                        End If
                                                    End If
                                                    LIM_VAR2 = "[Line#" & line_num & ": " & lim_var & "] "
                                                    'LTL_Val1 = (Remove_units(Replace(LTL, Lim_Vars2(i), lim_var_sub_0)))
                                                Else
                                                    LTL_Val1 = ""
                                                    LTL_note = ""
                                                End If
                                                'LTL_unit1 = Strip(lim_var_sub, False)
                                                LTL_unit1 = UNIT2DLOG
                                            End If
                                        End If

'Log only those that contain 1 variable after searching is done
                                        If var_cntr = 1 And UBound(Lim_Vars2) = 0 Then
                                            If ul = True Then
                                                lim_var_sub1 = "(" & Replace(lim_var, key, "") & ")" 'remove "A1=",  added () to avoid multiplication/division of part of the var_sub only.
                                                'lim_var_sub_0_1 = Strip(lim_var_sub, True)
                                                lim_var_sub1 = Convert_Units(lim_var_sub1, UNIT2DLOG)
                                                lim_var_sub_0_1 = Remove_units(lim_var_sub1) 'Remove units but retain values and operators
                                                ext_key = key
                                                line_num1 = line_num
                                                lim_var1 = lim_var
                                            End If
                                            If ll = True Then
                                                lim_var_sub1 = "(" & Replace(lim_var, key, "") & ")" 'remove "A1=",  added () to avoid multiplication/division of part of the var_sub only.
                                                'lim_var_sub_0_1 = Strip(lim_var_sub, True)
                                                lim_var_sub1 = Convert_Units(lim_var_sub1, UNIT2DLOG)
                                                lim_var_sub_0_1 = Remove_units(lim_var_sub1) 'Remove units but retain values and operators
                                                ext_key = key
                                                line_num1 = line_num
                                                lim_var1 = lim_var
                                            End If
                                        End If
                                        
                                    End If
                                    
                                End If 'if key found
                             End If ' if lim_vars2 not empty
                        End If ' if line not comment
                    Next j 'valid_str
                    
'                    If h = 1 Then t = t + 1
'                    If t > 10 Then GoTo EXIT_TL_LOOP 'limit search to 10 lines after last key was found so as not to search everyline to the top
NEXT_LINE1:
                Next m 'line array
        
EXIT_LOOP:
            
        Next i 'next limit variable
        
        'if loop is complete and counter is still 1
            If var_cntr = 1 And UBound(Lim_Vars2) = 0 Then
                If ul = True Then
                    'UTL = lim_var_sub1
                    'UTL_Val1 = Replace(UTL, Lim_Vars2(0), lim_var_sub_0_1)
                    If lim_var_sub_0 <> "" Then
                        UTL_note = "UL=" & Replace(Replace(UTL, Lim_Vars2(0), Replace(lim_var1, ext_key, "")), " ", "") & Chr(10) & _
                                    "[Line#" & line_num1 & ": " & lim_var1 & "]" & Chr(10) & "Variable Nth Instance Used For Search: 1 " & Chr(10) & "NOTE: " & comment
                        'UTL_Val1 = (Remove_units(Replace(UTL, Lim_Vars2(0), lim_var_sub_0_1)))
                        UTL_Val1 = Convert_Units((Replace(UTL, Lim_Vars2(0), lim_var_sub_0_1)), UNIT2DLOG)
                        UTL_Val1 = Remove_units(UTL_Val1)
                        If Strip2(UTL_Val1, False) = "" Then
                            UTL_Val1 = "=" & UTL_Val1
                        Else
                            'UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(0), lim_var_sub1), " ", "")
                            UTL_Val1 = CStr(Evaluate(Convert_Units(Replace(Replace(UTL, Lim_Vars2(0), lim_var_sub1), " ", ""), UNIT2DLOG)))
                            If InStr(1, UTL_Val1, "Error") > 0 Or Check4CellAdd(Replace(UTL, Lim_Vars2(0), lim_var_sub_0_1)) = True Then
                                UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(0), lim_var_sub), " ", "")
                                If SUB_MATCH_UNITS = False Then
                                    UTL_Val1 = Remove_units(UTL_Val1)
                                    UTL_Val1 = CStr(Evaluate(Replace(UTL_Val1, "'=", "=")))
                                    If InStr(1, UTL_Val1, "Error") Or UTL_Val1 = "0" Then UTL_Val1 = "'=" & Replace(Replace(UTL, Lim_Vars2(0), lim_var_sub), " ", "")
                                End If
                            End If
                        End If
                    Else
                        UTL_Val1 = ""
                        UTL_note = ""
                    End If
                    'UTL_unit1 = Strip(lim_var_sub1, False)
                    UTL_unit1 = UNIT2DLOG
                End If
                If ll = True Then
                    'LTL = lim_var_sub1
                    'LTL_Val1 = Replace(LTL, Lim_Vars2(0), lim_var_sub_0_1)
                    If lim_var_sub_0 <> "" Then
                        LTL_note = "LL=" & Replace(Replace(LTL, Lim_Vars2(0), Replace(lim_var1, ext_key, "")), " ", "") & Chr(10) & _
                                    "[Line#" & line_num1 & ": " & lim_var1 & "]" & Chr(10) & "Variable Nth Instance Used For Search: 1 " & Chr(10) & "NOTE: " & comment
                        'LTL_Val1 = (Remove_units(Replace(LTL, Lim_Vars2(0), lim_var_sub_0_1)))
                        LTL_Val1 = Convert_Units((Replace(LTL, Lim_Vars2(0), lim_var_sub_0_1)), UNIT2DLOG)
                        LTL_Val1 = Remove_units(LTL_Val1)
                        If Strip2(LTL_Val1, False) = "" Then
                            LTL_Val1 = "=" & LTL_Val1
                        Else
                            'LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(0), lim_var_sub1), " ", "")
                            LTL_Val1 = CStr(Evaluate(Convert_Units(Replace(Replace(LTL, Lim_Vars2(0), lim_var_sub1), " ", ""), UNIT2DLOG)))
                            If InStr(1, LTL_Val1, "Error") > 0 Or Check4CellAdd(Replace(LTL, Lim_Vars2(0), lim_var_sub_0_1)) = True Then
                                LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(0), lim_var_sub1), " ", "")
                                If SUB_MATCH_UNITS = False Then
                                    LTL_Val1 = Remove_units(LTL_Val1)
                                    LTL_Val1 = CStr(Evaluate(Replace(LTL_Val1, "'=", "=")))
                                    If InStr(1, LTL_Val1, "Error") Or LTL_Val1 = "0" Then LTL_Val1 = "'=" & Replace(Replace(LTL, Lim_Vars2(0), lim_var_sub1), " ", "")
                                End If

                            End If
                        End If
                    Else
                        LTL_Val1 = ""
                        LTL_note = ""
                    End If
                    'LTL_unit1 = Strip(lim_var_sub1, False)
                    LTL_unit1 = UNIT2DLOG
                End If
            End If
            'clear Lim_Vars array
            For h = 0 To UBound(Lim_Vars2)
                Lim_Vars2(h) = ""
            Next h
        
        End If
    'End If 'UTL
    
    If ll = True Then
        'If LTL_Val = "" And LTL_Val1 = "" And search_all_counter = 0 And LIM_VARS_INDEX > 0 Then
        If LTL_Val1 = "" And search_all_counter = 0 And LIM_VARS_INDEX > 0 Then
            search_all_counter = search_all_counter + 1
            GoTo RESEARCH
        End If
    End If
    If ul = True Then
        'If UTL_Val = "" And UTL_Val1 = "" And search_all_counter = 0 And LIM_VARS_INDEX > 0 Then
        If UTL_Val1 = "" And search_all_counter = 0 And LIM_VARS_INDEX > 0 Then
            search_all_counter = search_all_counter + 1
            GoTo RESEARCH
        End If
    End If
    
    'parser_main.output_frame.Caption = "Logs"
    'DoEvents

End Function

'Check line for multiple instances of REM and \ (Line feed) and obtain valid strings not commented out
Public Function REM_Check(ByVal str As String)

    Dim rem_1st As Integer, rem_2nd As Integer, rem_3rd As Integer, i As Integer
    Dim bslash_1st As Integer, bslash_2nd As Integer, bslash_3rd As Integer
    Dim key As String, segment As String, s As Integer, t As Integer, m As Integer
    Dim condi_statement As String, str_arr() As String, k As Integer
    
'    VALID_STR(0) = ""
'    VALID_STR(1) = ""
'    VALID_STR(2) = ""
'    VALID_STR(3) = ""
    
    'str = "A(11)=0.2UA \ A(12)=20UA \ ABS MAX ICC @ 18.5V, OUTS OFF"
    'check if string is not empty
    
    ' ~~~~~~~~~~~~~~~~~~~ 1.1.3.2 ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    condi_statement = ""
    
    'str_arr = Split(str)
    'For k = 0 To UBound(str_arr)
    '    If str_arr(k) <> "" Then
    '        i = i + 1
    '    End If
    '    If i = 2 Then
    '        If InStr(1, str_arr(k), "REM") = 1 Then
    '            str = ""
    '        End If
    '        Exit For
    '    End If
    'Next k
    ' ~~~~~~~~~~~~~~~~~~~ end of 1.1.3.2 ~~~~~~~~~~~~~~~~~~~~~~~~~~~
    
    If str <> "" Then
    
        VALID_STR = Split(str, "\")
    
        'remove leading or trailing spaces
        For i = 0 To UBound(VALID_STR)
        
            's = InStr(1, VALID_STR(i), "REM ") + InStr(1, VALID_STR(i), "REMDLOG ") + InStr(1, VALID_STR(i), "REMIF ") + InStr(1, VALID_STR(i), "REMMODE")
            'If s > 0 Or VALID_STR(i) = "REM" Then
            '    VALID_STR(i) = "" ' blank the string if REM is detected
            'End If
            
            ' ~~~~~~~~~~~~~~~~~~~ 1.1.3.2 ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
            s = 0
            str_arr = Split(VALID_STR(i))
            For k = 0 To UBound(str_arr)
                If str_arr(k) <> "" Then
                    s = s + 1
                End If
                If (i > 0 And s = 1) Or (i = 0 And s = 2) Then
                    If InStr(1, str_arr(k), "REM") = 1 Then
                        VALID_STR(i) = ""
                    End If
                    Exit For
                End If
            Next k
            
            If i = 0 And VALID_STR(i) <> "" Then ' if 1st index
                t = InStr(1, VALID_STR(i), " IF ")
                k = InStr(1, VALID_STR(i), " THEN ")
                m = InStr(1, VALID_STR(i), "<")
                If m = 0 Then m = InStr(1, VALID_STR(i), ">")
                If m = 0 Then m = InStr(1, VALID_STR(i), "=")
                If k > t And m < k And t <> 0 And k <> 0 And m <> 0 Then
                    condi_statement = Mid(VALID_STR(i), t, (k + 6) - t)
                End If
            End If
            If i > 0 And VALID_STR(i) <> "" Then
                If condi_statement <> "" And VALID_STR(i) <> "" Then
                    VALID_STR(i) = condi_statement & Trim(VALID_STR(i))
                End If
            End If
            ' ~~~~~~~~~~~~~~~~~~~ end of 1.1.3.2 ~~~~~~~~~~~~~~~~~~~~~~~~~~~
            
            If VALID_STR(i) <> "" Then VALID_STR(i) = TrimAll(VALID_STR(i)) 'Trim(VALID_STR(i))
            
        Next i
    Else
        VALID_STR = Split(str, "")
    End If

End Function

Private Function TrimAll(Text As String) As String

    Const toRemove As String = " " & vbTab '& vbCr & vbLf 'what to remove
    
    Dim s As Long: s = 1
    Dim e As Long: e = Len(Text)
    Dim C As String
    
    If e = 0 Then Exit Function 'zero len string
    
    Do 'how many chars to skip on the left side
        C = Mid(Text, s, 1)
        If C = "" Or InStr(1, toRemove, C) = 0 Then Exit Do
        s = s + 1
    Loop
    Do 'how many chars to skip on the right side
        C = Mid(Text, e, 1)
        If e = 1 Or InStr(1, toRemove, C) = 0 Then Exit Do
        e = e - 1
    Loop
    TrimAll = Mid(Text, s, (e - s) + 1) 'return remaining text

End Function

Public Function RemoveDupesColl(MyArray As Variant) As Variant
'DESCRIPTION: Removes duplicates from your array using the collection method.
'NOTES: (1) This function returns unique elements in your array, but
' it converts your array elements to strings.
'SOURCE: https://wellsr.com
'-----------------------------------------------------------------------
    Dim i As Long
    Dim arrColl As New Collection
    Dim arrDummy() As Variant
    Dim arrDummy1() As Variant
    Dim item As Variant
    ReDim arrDummy1(LBound(MyArray) To UBound(MyArray))

    For i = LBound(MyArray) To UBound(MyArray) 'convert to string
        arrDummy1(i) = CStr(MyArray(i))
    Next i
    On Error Resume Next
    For Each item In arrDummy1
       arrColl.Add item, item
    Next item
    Err.clear
    ReDim arrDummy(LBound(MyArray) To arrColl.count + LBound(MyArray) - 1)
    i = LBound(MyArray)
    For Each item In arrColl
       arrDummy(i) = item
       i = i + 1
    Next item
    RemoveDupesColl = arrDummy
End Function

Public Function GetFolder() As String

    Dim fldr As FileDialog
    Dim sItem As String
    Set fldr = Application.FileDialog(msoFileDialogFolderPicker)
    With fldr
        .Title = "Select a Folder"
        .AllowMultiSelect = False
        .InitialView = msoFileDialogViewDetails
        '.InitialFileName = Application.DefaultFilePath
        .InitialFileName = PREV_FOLDER & "\"
        If .Show <> -1 Then GoTo NextCode
        sItem = .SelectedItems(1)
    End With
NextCode:
    
    If sItem = "" Then
        If PREV_FOLDER = "" And parser_main.dir_input = "" Then
            PREV_FOLDER = CStr(Environ("USERPROFILE") & "\" & "Documents")
        ElseIf parser_main.dir_input <> "" Then
            PREV_FOLDER = parser_main.dir_input
        End If
        GetFolder = PREV_FOLDER
    Else
        GetFolder = sItem
    End If
    
    Set fldr = Nothing
    
End Function

Public Function Post(tbxEditBox As MSForms.TextBox, sNewText As String, overwrite As Boolean)
    With tbxEditBox
        .SetFocus '//required
        If Len(sNewText) + Len(.Text) > MAXCHARS Then
            'Scroll some text off the top to make more room
            .Text = Mid$(.Text, InStr(100 + Len(sNewText), _
               .Text, vbCrLf) + 2)
        End If
        If overwrite = True Then
            .SetFocus
            .SelStart = PREV_LEN
            .Text = Mid(.Text, 1, PREV_LEN)
            .SelText = sNewText
            .SelLength = Len(.Text)
        Else
            .SetFocus
            .SelStart = Len(.Text)
            .SelText = sNewText
            PREV_LEN = Len(.Text) ' - Len(sNewText)
            .SelLength = Len(.Text)
        End If
        
    End With
End Function

Public Function Init_UserForm()

    Dim username As String, answer As String

    APP_VERSION = "Rev. 1.1.8.3"

    parser_main.mode1_select.List = Array("0", "1", "2", "3", "4", "5", "6", "ALL")
    parser_main.mode1_select.Text = parser_main.mode1_select.List(7)
    
    parser_main.mode2_select.List = Array("0", "1", "2", "3", "4", "5", "6", "ALL")
    parser_main.mode2_select.Text = parser_main.mode1_select.List(7)
    
    parser_main.mode3_select.List = Array("0", "1", "2", "3", "4", "5", "6", "ALL")
    parser_main.mode3_select.Text = parser_main.mode1_select.List(7)
    
    parser_main.mode4_select.List = Array("0", "1", "2", "3", "4", "5", "6", "ALL")
    parser_main.mode4_select.Text = parser_main.mode1_select.List(7)
    parser_main.progress_bar.Width = 0
    
    parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]"
    
    If parser_main.modeautodetect = True Then
        parser_main.mode1_select.Enabled = False
        parser_main.mode2_select.Enabled = False
        parser_main.mode3_select.Enabled = False
        parser_main.mode4_select.Enabled = False
    End If
    
    username = Environ("USERNAME")
    
    DEBUG_RUN = False ' init state
    
    If username = "JPalon" Then
        
        answer = MsgBox("Hi Julius. Is this a DEBUG run?", vbQuestion + vbYesNo, "DEBUG OPTIONS")
        If answer = vbNo Then
            DEBUG_RUN = False
            DLOG_LIM_FILE_Clicked = False
        Else
            DEBUG_RUN = True
        End If
        
    End If
    
End Function

Public Function Check_Mode(ByVal current_line As String, ByVal index As Integer, ByVal DLOG As Boolean)
    
    Dim i As Integer, s As Integer, j As Integer, k As Integer
    Dim Keys1 As Variant, Keys2 As Variant, Keys3 As Variant, Keys4 As Variant, key As Variant

                '   0,          1,          2,         3,       4          ALL
    Keys1 = Array("MODE1=0", "MODE1=1", "MODE1=2", "MODE1=3", "MODE1=4", "MODE")
    Keys2 = Array("MODE2=0", "MODE2=1", "MODE2=2", "MODE2=3", "MODE2=4", "MODE")
    Keys3 = Array("MODE3=0", "MODE3=1", "MODE3=2", "MODE3=3", "MODE3=4", "MODE")
    Keys4 = Array("MODE4=0", "MODE4=1", "MODE4=2", "MODE4=3", "MODE4=4", "MODE")
    
    If current_line <> "" Then
    'For j = 0 To UBound(VALID_STR)
        For i = 0 To 5
            If parser_main.mode1_select.value = i Then
                key = Keys1(i)
                s = InStr(1, current_line, key)
                If s > 0 And s < Len(current_line) Then
                    If DLOG = False Then lim_line_arr(index) = current_line
                    If DLOG = True Then DLOG_LINE_ARR(index) = current_line
                Else
                    If DLOG = False Then lim_line_arr(index) = ""
                    If DLOG = True Then DLOG_LINE_ARR(index) = ""
                End If
            End If
        Next i
        
        For i = 0 To 5
            If parser_main.mode2_select.value = i Then
                key = Keys2(i)
                s = InStr(1, current_line, key)
                If s > 0 And s < Len(current_line) Then
                    If DLOG = False Then lim_line_arr(index) = current_line
                    If DLOG = True Then DLOG_LINE_ARR(index) = current_line
                Else
                    If DLOG = False Then lim_line_arr(index) = ""
                    If DLOG = True Then DLOG_LINE_ARR(index) = ""
                End If
            End If
        Next i
        
        For i = 0 To 5
            If parser_main.mode3_select.value = i Then
                key = Keys3(i)
                s = InStr(1, current_line, key)
                If s > 0 And s < Len(current_line) Then
                    If DLOG = False Then lim_line_arr(index) = current_line
                    If DLOG = True Then DLOG_LINE_ARR(index) = current_line
                Else
                    If DLOG = False Then lim_line_arr(index) = ""
                    If DLOG = True Then DLOG_LINE_ARR(index) = ""
                End If
            End If
        Next i
        
        For i = 0 To 5
            If parser_main.mode4_select.value = i Then
                key = Keys4(i)
                s = InStr(1, current_line, key)
                If s > 0 And s < Len(current_line) Then
                    If DLOG = False Then lim_line_arr(index) = current_line
                    If DLOG = True Then DLOG_LINE_ARR(index) = current_line
                Else
                    If DLOG = False Then lim_line_arr(index) = ""
                    If DLOG = True Then DLOG_LINE_ARR(index) = ""
                End If
            End If
        Next i
    'Next j
    End If
End Function

Public Function Check_Line_If_Comment(ByVal strline As String)
    
    Dim s As Integer, t As Integer
    
    s = InStr(1, strline, " REM")
    t = InStr(1, strline, "\")
    
    If s > 0 And t = 0 And s < 13 Then
        COMMENT_FLAG = True
    Else
        COMMENT_FLAG = False
    End If

End Function

Public Function Check_Line_If_Conditional(ByVal strline As String)
    
    Dim s As Integer, t As Integer
    Dim mode_keys As Variant, key As Variant
    Dim IS_MODE As Boolean
    
    MODE_FLAG = False ' init
    '============== search strings for conditional lines ====================
    'Check if the line contains MODE = 1,2,3 etc
    mode_keys = Array("MODE1", "MODE2", "MODE3", "MODE4")
    For Each key In mode_keys
    s = InStr(1, strline, key)
        If s > 0 And Len(key) < Len(strline) Then
            IS_MODE = True
        Else
            IS_MODE = False
        End If
        MODE_FLAG = MODE_FLAG Or IS_MODE
    Next key
    
    key = "IF"
    s = InStr(1, strline, key)
    If s > 0 Then
        CURR_IF_FLAG = True
    Else
        CURR_IF_FLAG = False
    End If
    
    key = "THEN"
    s = InStr(1, strline, key)
    If s > 0 Then
        CURR_THEN_FLAG = True
    Else
        CURR_THEN_FLAG = False
    End If
    
    key = "GOTO"
    s = InStr(1, strline, key)
    If s > 0 Then
        CURR_GOTO_FLAG = True
    Else
        CURR_GOTO_FLAG = False
    End If
                                 
End Function

Public Function Check_Line_If_Dlog(ByVal strline As String)
    
    Dim key As String, s As Integer
    'Dim linenum As String
    'strline= "12000 IF I=2 THEN DLOG A MA 5.2 "SDA INPUT LOW LEVEL (VDD=5.5V): CHGEN I""
    
    'Search line for "DLOG"
    key = "DLOG "
    s = InStr(1, strline, key) + InStr(1, strline, "\" & key)
    'ensure that the next line is TEST
    'If s > 0 And x < UBound(lines) Then t = InStr(1, lines(x + 1), " TEST")
    'If s > 0 And Len(key) < Len(Line) And MODE_FLAG = False And t > 0 Then
    If s > 0 And Len(key) < Len(strline) Then 'And MODE_FLAG = False And InStr(1, strline, Chr(34)) > 0 Then ' removed, some DLOG doesn't have the ""
        line_num = Get_LineNum(strline)
        DLOG_LINE = strline
        DLOG_INDEX = 0 'reset DLOG_LINE_ARRAY counter
        CURR_LINE_DLOG = True
    ElseIf s > 0 And Len(key) < Len(strline) And MODE_FLAG = True Then 'And InStr(1, strline, Chr(34)) > 0 Then 'DLOG_LINE has multiple conditions
        line_num = Get_LineNum(strline)
        ReDim Preserve DLOG_LINE_ARR(DLOG_INDEX)
        DLOG_LINE_ARR(DLOG_INDEX) = strline
        DLOG_INDEX = DLOG_INDEX + 1
        CURR_LINE_DLOG = True
    Else
        CURR_LINE_DLOG = False
        DLOG_INDEX = 0
    End If

End Function

Public Function Remove_Extra_Mode_Conditions(ByVal strline As String, output_str As String)
Dim y As String, h As Integer, s As Integer

    If strline <> "" Then
               
        For h = 1 To Len(strline)
        y = Mid(strline, h, 7)
        If y Like "MODE?>#" Or y Like "MODE?<#" Then
            s = InStr(1, strline, " MODE")
            If s > 0 And s < Len(strline) Then
                output_str = Mid(strline, s + 8, Len(strline) - (s + 7))
            End If
        End If
        Next h
        
        For h = 1 To Len(strline)
        y = Mid(strline, h, 8)
        If y Like "MODE?<>#" Or y Like "MODE?<=#" Or y Like "MODE?>=#" Then
            s = InStr(1, strline, " MODE")
            If s > 0 And s < Len(strline) Then
                output_str = Mid(strline, s + 9, Len(strline) - (s + 8))
            End If
        End If
        Next h
        
    End If

End Function

Public Function Remove_Var_Strings(ByVal input_str As String, ByVal str2remove As String, result_str As String)

    Dim s As Integer, t As Integer, u As Integer
    
    s = InStr(1, input_str, str2remove)
    t = Len(str2remove)
    u = Len(input_str)
    If s > 0 And t < u Then
        
        result_str = Trim(Mid(input_str, s + t))
        
    End If

End Function


Public Function Check_Trial_Period()
    'Expiration date
    Dim Edate As Date
    Edate = Format("12/31/2026", "MM/DD/YYYY") ' Replace this with the date you want
    EXPIRED = False
    If Date >= Edate + 0 And DEBUG_RUN = False Then
        MsgBox "Trial period for this app has already expired. Please contact " _
                & "julius.palon@analog.com for the latest version. The workbook will now close. Thanks!", vbInformation, "APP EXPIRED"
    EXPIRED = True
    ActiveWorkbook.Close
    End If

End Function

Public Function DeleteSheets(count As Integer)
    Dim xWs As Worksheet
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    count = 0
    For Each xWs In Application.ActiveWorkbook.Worksheets
        If xWs.Name <> "Home" And xWs.Name <> "Reference" Then
            count = count + 2 'do not count home & reference
            xWs.Delete
        End If
    Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Function

Public Function Clean_up_vars()

    UTL = ""
    UTL_Val = ""
    UTL_Val1 = ""
    UTL_unit = ""
    UTL_unit1 = ""
    
    LTL = ""
    LTL_Val = ""
    LTL_Val1 = ""
    LTL_unit = ""
    LTL_unit1 = ""

End Function

Public Function Remove_units(ByVal str As String) As Variant

    Dim key As Variant, Keys() As Variant, h As Integer
    Dim y As String, j As String, k As String, s As String
    
    Keys = Array("V/V", "V/MV", "V/NV", "V/MS", "MV", "UV", "NV", "V", "UA", "NA", "MA", "PA", "A", "DB", "KHZ", _
            "MHZ", "HZ", "MOHMS", "KOHMS", "GOHMS", "OHMS", "MOHM", "GOHM", "KOHM", "OHM", "%", "DBM", "NS", "MS", "US", "PS", "S", "LSB", "PPM", "DGR", " ")
    
'    For h = 1 To Len(str)
'        y = Mid(str, h, 2)
'        j = Mid(str, h, 3)
'        k = Mid(str, h, 4)
'        's = Mid(strline, h, 5)
'        '           A(1)                        A(12)                      A1                   A12
'        If j Like "[A-Za-z]([0-9])" Or k Like "[A-Za-z](##)" Or y Like "[A-Za-z][1-9]" Or j Like "[A-Za-z][1-9][1-9]" Then
'            Remove_units = ""
'        Else
            For Each key In Keys
                str = Replace(str, key, "")
            Next key
            Remove_units = str
'        End If
'    Next h
        
End Function

'Checks if the variable being datalogged is existing on the limit line
Public Function DLOG_MATCH_LIM(ByVal datalog_line As String, ByVal limit_line As String) As Boolean

    Dim string_arr As Variant, tnum As String, var2dlog As String
    Dim d As Integer, i As Integer, k As Integer, dlog_str As String
    
    var2dlog = ""
    k = 0
    d = 0
    
    'split line into VALID strings' remove comment line
    REM_Check (datalog_line)
    
    'check if this valid string is the dlog line
    For i = 0 To UBound(VALID_STR)
        d = InStr(1, VALID_STR(i), "DLOG ")
        If d > 0 And d < Len(VALID_STR(i)) Then
            dlog_str = Trim(VALID_STR(i))
            DLOG_LINE_COMM = dlog_str
            'k = k + 1
            Exit For
        End If
    Next i
        
    If dlog_str <> "" Then
        'get the line number
        string_arr = Split(datalog_line, " ")
        tnum = string_arr(0) ' 1st index
        
'        If Trim(tnum) = "6470" Then
'            Debug.Print " pause"
'        End If
        
        'get the variable that is being datalogged
        d = 0
        string_arr = Split(Trim(datalog_line))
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
        
        'Check if the variable is present in the limit line
        d = InStr(1, limit_line, var2dlog & ")") + InStr(1, limit_line, var2dlog & ">") + InStr(1, limit_line, var2dlog & ")") _
            + InStr(1, limit_line, var2dlog & "+") + InStr(1, limit_line, var2dlog & "-") + InStr(1, limit_line, var2dlog & "/") _
            + InStr(1, limit_line, var2dlog & "*") + InStr(1, limit_line, var2dlog & "<")
'        d = InStr(1, VALID_STR(k), var2dlog & ">") + InStr(1, VALID_STR(k), var2dlog & "<") _
'            + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & "<") + InStr(1, VALID_STR(k), "(" & var2dlog & ")" & ">")
'                + InStr(1, VALID_STR(k), var2dlog & "<") + InStr(1, VALID_STR(k), var2dlog & ">") _
'                + InStr(1, VALID_STR(k), "(" & var2dlog & "-") + InStr(1, VALID_STR(k), "(" & var2dlog & "+") _
'                + InStr(1, VALID_STR(k), "(" & var2dlog & "/") + InStr(1, VALID_STR(k), "(" & var2dlog & "*") _
'                + InStr(1, VALID_STR(k), "-" & var2dlog & ")") + InStr(1, VALID_STR(k), "+" & var2dlog & ")") _
'                + InStr(1, VALID_STR(k), "/" & var2dlog & ")") + InStr(1, VALID_STR(k), "*" & var2dlog & ")")
        If d > 0 Then
            DLOG_MATCH_LIM = True
            LIM_LINE_COMM = limit_line
        Else
            DLOG_MATCH_LIM = False
            LIM_LINE_COMM = ""
        End If
        
    End If

    VAR2DLOG_COMMENT = var2dlog
    
End Function

'Public Function Extract_Tnum(ByVal strline As String, output As Variant)
'
'    Dim comma As Integer, backslash As Integer, teststr As Integer
'    Dim tnum_line As String, s As Integer
'
'    comma = InStr(1, strline, ",")
'    backslash = InStr(1, strline, "\")
'    teststr = InStr(1, strline, "TEST #")
'    If teststr > 0 Then
'        output = "" 'clear everytime "TEST #" is found
'        If (comma > backslash) Or (comma = 0 And backslash > 0) Then
'            'Trim until the \ REM
'            tnum_line = Mid(strline, 1, backslash)
'            If (Strip(Getstring(tnum_line, "# "), True)) <> "" And teststr > 0 Then
'                output = Strip(Getstring(tnum_line, "# "), True)
'                'Rng.Offset(n, col_tnum).Value = tnum1
'            End If
'        ElseIf comma = 0 And backslash = 0 Then
'            s = InStr(1, strline, "#")
'            tnum_line = Mid(strline, s + 1, Len(strline) - s)
'            output = Trim(tnum_line)
'            'Rng.Offset(n, col_tnum).Value = ""
'        End If
'        ' "+" character detected prior REM so probably tnum is a variable
'        s = InStr(1, strline, "+")
'        If s > 0 And s < backslash Then
'            output = ""
'        End If
'    End If
'
'End Function

Public Function Assess_Comments()

    Dim s As Integer, i As Integer, t As Integer, w As Integer
    Dim u As Integer, y As Integer, ui As Integer, yi As Integer
    Dim z As Integer 'ver 1.1.1.1
    Dim temp_str As String '1.1.2.2
    
    w = InStr(1, LIM_LINE_COMM, VAR2DLOG_COMMENT & "<>") _
        + InStr(1, LIM_LINE_COMM, VAR2DLOG_COMMENT & " <>") _
        + InStr(1, LIM_LINE_COMM, "(" & VAR2DLOG_COMMENT & ")" & "<>") _
        + InStr(1, LIM_LINE_COMM, "(" & VAR2DLOG_COMMENT & " )" & "<>") _
        + InStr(1, LIM_LINE_COMM, "( " & VAR2DLOG_COMMENT & ")" & "<>") _
        + InStr(1, LIM_LINE_COMM, "( " & VAR2DLOG_COMMENT & " )" & "<>")
        
    u = InStr(1, LIM_LINE_COMM, "ABS(" & VAR2DLOG_COMMENT & ")>") _
        + InStr(1, LIM_LINE_COMM, "ABS(" & VAR2DLOG_COMMENT & ") >") _
        + InStr(1, LIM_LINE_COMM, "ABS (" & VAR2DLOG_COMMENT & ")>") _
        + InStr(1, LIM_LINE_COMM, "ABS (" & VAR2DLOG_COMMENT & " )>") _
        + InStr(1, LIM_LINE_COMM, "ABS( " & VAR2DLOG_COMMENT & ")>") _
        + InStr(1, LIM_LINE_COMM, "ABS( " & VAR2DLOG_COMMENT & " )>") _
        + InStr(1, LIM_LINE_COMM, "ABS" & VAR2DLOG_COMMENT & ">") 'ABS(A-B), var2dlog is (A-B) - 1.0.7.4
        
    y = InStr(1, LIM_LINE_COMM, "ABS(" & VAR2DLOG_COMMENT & ")<") _
        + InStr(1, LIM_LINE_COMM, "ABS(" & VAR2DLOG_COMMENT & ") <") _
        + InStr(1, LIM_LINE_COMM, "ABS (" & VAR2DLOG_COMMENT & ")<") _
        + InStr(1, LIM_LINE_COMM, "ABS (" & VAR2DLOG_COMMENT & " )<") _
        + InStr(1, LIM_LINE_COMM, "ABS( " & VAR2DLOG_COMMENT & ")<") _
        + InStr(1, LIM_LINE_COMM, "ABS( " & VAR2DLOG_COMMENT & " )<") _
        + InStr(1, LIM_LINE_COMM, "ABS" & VAR2DLOG_COMMENT & "<") 'ABS(A-B), var2dlog is (A-B) - 1.0.7.4
        
    z = InStr(1, LIM_LINE_COMM, "ABS(" & VAR2DLOG_COMMENT & ")<") _
        + InStr(1, LIM_LINE_COMM, "ABS(" & VAR2DLOG_COMMENT & ") <") _
        + InStr(1, LIM_LINE_COMM, "ABS (" & VAR2DLOG_COMMENT & ")<") _
        + InStr(1, LIM_LINE_COMM, "ABS (" & VAR2DLOG_COMMENT & " )<") _
        + InStr(1, LIM_LINE_COMM, "ABS( " & VAR2DLOG_COMMENT & ")<") _
        + InStr(1, LIM_LINE_COMM, "ABS( " & VAR2DLOG_COMMENT & " )<")
        
    ui = InStr(1, LIM_LINE_COMM, VAR2DLOG_COMMENT & ">") _
        + InStr(1, LIM_LINE_COMM, VAR2DLOG_COMMENT & " >")
        
    yi = InStr(1, LIM_LINE_COMM, VAR2DLOG_COMMENT & "<") _
        + InStr(1, LIM_LINE_COMM, VAR2DLOG_COMMENT & " <")
        
    '1.1.3.4 - revert to the original var2dlog instead of var2dlog_2
    VAR2DLOG_COMMENT = VAR2DLOG_ORIG
    
    'Fill lower limit should absolute value is found.
    If UTL_Val <> "" And LTL_Val = "" And u > 0 Then
        If InStr(1, UTL_Val, "=") = 1 Then
            LTL_Val = Replace(UTL_Val, "=", "=-(") & ")"
        Else
            LTL_Val = "-" & UTL_Val
        End If
        LTL_note = "The absolute value of '" & VAR2DLOG_COMMENT & "' is being compared to the limit - mirrored upper limit."
    'case that if the abs max limit is detected as LTL 1.0.1.4
    ElseIf LTL_Val <> "" And UTL_Val = "" And y > 0 And InStr(1, LTL_Val, "-") = 0 And InStr(1, LIM_LINE_COMM, " THEN FAIL") = 0 _
        And InStr(1, LIM_LINE_COMM, " THEN  FAIL") = 0 Then
        UTL_Val = LTL_Val ' pass the LTL value to UTL_Val
        If InStr(1, LTL_Val, "=") = 1 Then
            LTL_Val = Replace(LTL_Val, "=", "=-(") & ")"
            'Make the LTL the UTL
        Else
            LTL_Val = "-" & UTL_Val
        End If
        UTL_note = "The absolute value of '" & VAR2DLOG_COMMENT & "' is being compared to the limit - mirrored lower limit."
    'ver 1.1.1.1 - absolute value should be less than the limit specified suggests the upper limit should be the negated lower limit
    ElseIf LTL_Val <> "" And UTL_Val = "" And z > 0 And InStr(1, LTL_Val, "-") = 0 Then
        If InStr(1, LTL_Val, "=") = 1 Then
            'UTL_Val = Replace(LTL_Val, "=", "=-(") & ")" '1.1.5.6
            'LTL_Val = "" '1.1.5.6
        Else
            'UTL_Val = "-" & LTL_Val '1.1.5.6
            'LTL_Val = "" '1.1.5.6
        End If
        UTL_note = "Abs value of the reading probably means it is negative, thus the upper limit should be the negated lower limit."
    End If
    
    '1.0.3.2
    If yi > 0 And ui = 0 And (InStr(1, LIM_LINE_COMM, " THEN FAIL") > 0 Or InStr(1, LIM_LINE_COMM, " THEN  FAIL") > 0) Then
        If UTL_Val <> "" And LTL_Val = "" Then
            LTL_Val = UTL_Val 'move the value to lower limit
            UTL_Val = ""
        End If
    End If
    
    '1.0.3.2
    If ui > 0 And yi = 0 And (InStr(1, LIM_LINE_COMM, " THEN FAIL") > 0 Or InStr(1, LIM_LINE_COMM, " THEN  FAIL") > 0) Then
        If LTL_Val <> "" And UTL_Val = "" Then
            UTL_Val = LTL_Val 'move the value to lower limit
            LTL_Val = ""
        End If
    End If
    
    '~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    '1.1.2.1 - IF MODE2=1 THEN IF A<0.1V THEN GO TO 14230 \ REM EFR becomes lower limit instead of upper
    If InStr(1, LIM_LINE_COMM, " GO TO ") <> 0 Or InStr(1, LIM_LINE_COMM, " GO  TO ") <> 0 Then
        'Count # of <
        temp_str = LIM_LINE_COMM
        Call Remove_Extra_Mode_Conditions(temp_str, temp_str)
        s = 0
        For i = 1 To Len(temp_str)
            If Mid(temp_str, i, 1) = "<" Then
                s = s + 1
            End If
        Next i
        If s = 1 And InStr(1, temp_str, ">") = 0 Then 'only 1 occurrence of <
            If LTL_Val <> "" And UTL_Val = "" Then
                UTL_Val = LTL_Val 'pass the value to the upper limit
                LTL_Val = "" 'clear lower limit
            End If
        End If
        
        'Count # of >
        s = 0
        For i = 1 To Len(temp_str)
            If Mid(temp_str, i, 1) = ">" Then
                s = s + 1
            End If
        Next i
        If s = 1 And InStr(1, temp_str, "<") = 0 Then 'only 1 occurrence of >
            If UTL_Val <> "" And LTL_Val = "" Then
                LTL_Val = UTL_Val 'pass the value to the lower limit
                UTL_Val = "" 'clear lower limit
            End If
        End If
    End If 'end of swapping limits
    '~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    
    s = InStr(1, UTL, "/") + InStr(1, UTL, "*") + InStr(1, UTL, "(") + InStr(1, UTL, ")")
    t = InStr(1, LTL, "/") + InStr(1, LTL, "*") + InStr(1, LTL, "(") + InStr(1, LTL, ")")
    i = InStr(1, LTL, ">") + InStr(1, LTL, "<") + InStr(1, UTL, ">") + InStr(1, UTL, "<")
    If (s > 0 Or t > 0) And (LTL_Val = "" And UTL_Val = "") Then
        Comments = "If the limit variables are found but have no values, try disabling 'Auto Detect Modes' and 'Limit Set Selector' Autodetection on the * menu."
        'If LIM_INDEX = 0 Then
            'COMMENTS_LL = ""
            'COMMENTS_UL = ""
        'End If
    ElseIf i > 0 Then
        Comments = "It seems that there are extra limit conditions."
        COMMENTS_UL = LIM_LINE
    ElseIf w > 0 Then
        Comments = "Value should not be equal to the limit(s)."
        COMMENTS_LL = LIM_LINE
    Else
        If UTL <> "" And LTL <> "" Then
            Comments = "Lower and upper limits found."
        ElseIf UTL <> "" And LTL = "" Then
            Comments = "Upper limit found."
        ElseIf UTL = "" And LTL <> "" Then
            Comments = "Lower limit found."
        End If
    End If
    If DLOG_LINE <> "" And LIM_LINE = "" And UTL = "" And LTL = "" Then
        Comments = "No limits found."
    End If
    
    '1.1.1.8 - moved to parseref and parsemain
'    If REM_FAIL = True Then
'        Comments = "FAIL command was commented out, hence limits are irrelevant."
'    End If
    
    '1.1.1.9
'    If REM_FAIL = False And BOGUS_LIMITS = True Then
'        Comments = "Please check the limit condition, looks like it will never FAIL!."
'    End If

    '1.1.3.2 - blank values that are not numbers
    If Not IsNumeric(LTL_Val) Then
        'try to remove "=" 1st
        If Not IsNumeric(Replace(LTL_Val, "=", "")) Then
            LTL_Val = ""
        End If
    End If
    If Not IsNumeric(UTL_Val) Then
        'try to remove "=" 1st
        If Not IsNumeric(Replace(UTL_Val, "=", "")) Then
            UTL_Val = ""
        End If
    End If
    
    '1.1.3.4 - swap limits and negate them
    If NEGATED_LIMITS = True Then
        If LTL_Val <> "" And UTL_Val <> "" Then
            temp_str = LTL_Val
            LTL_Val = CStr(-1 * CDbl(UTL_Val))
            UTL_Val = CStr(-1 * CDbl(temp_str))
        ElseIf UTL_Val <> "" And LTL_Val = "" Then
            LTL_Val = CStr(-1 * CDbl(UTL_Val))
            UTL_Val = ""
        ElseIf LTL_Val <> "" And UTL_Val = "" Then
            UTL_Val = CStr(-1 * CDbl(LTL_Val))
            LTL_Val = ""
        End If
    End If

End Function

Public Function Gen_Tname_Comment()

    If LIM_INDEX = 0 Then
        TNAME_COMMENT = "Variable to datalog: '" & VAR2DLOG_COMMENT & "'" & Chr(10) _
                      & "Found on line #: " & LIM_LINE_COMM & Chr(10) _
                      & "Dlog line #: " & DLOG_LINE_COMM
    Else
        TNAME_COMMENT = "Variable to datalog: '" & VAR2DLOG_COMMENT & "'" & Chr(10) _
                      & "Found on line #: " & LIM_LINE_COMM & Chr(10) _
                      & "Dlog line #: " & DLOG_LINE_COMM
    End If
    
    'clear vars after passing into comment
    LIM_LINE_COMM = ""
    If LIM_INDEX = 0 Then
        DLOG_LINE_COMM = ""
        VAR2DLOG_COMMENT = ""
    End If
    
End Function

Sub FreezeCell()

   ActiveWindow.FreezePanes = False
   range("D2").Select
   ActiveWindow.FreezePanes = True
   
End Sub

Public Function IsVarArrayEmpty(anArray As Variant)

    Dim i As Integer
    
    On Error Resume Next
        i = UBound(anArray, 1)
    If Err.Number = 0 Then
        IsVarArrayEmpty = False
    Else
        IsVarArrayEmpty = True
    End If

End Function
