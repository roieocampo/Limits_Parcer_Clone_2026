Attribute VB_Name = "parse_main"
Option Explicit
'Public TEST_LIST() As Variant
Public LINENUM_DUPLICATE As Boolean
Public MODE_FILTER_CNTR As Long
Public AUTODETECT_MODE As Boolean
Public VAR_S(2) As String
Public VAR_S_VAL(2) As String
Public CUST_LINE_FILT_EN As Boolean
Public LEVEL2_SUB_EN As Boolean
Public LEVEL3_SUB_EN As Boolean
Public linenum_color As Long
Public tname_color As Long
Public unit_color As Long
Public ll_ul_color As Long
Public vars_color As Long
Public comments_color As Long
Public LINE_SKIP As Boolean

Public Function Parse_Tests()

    Dim test_item As String, f As Long
    Dim ws_ref As Worksheet, ref_rng As range
    Set ws_ref = Worksheets("Reference")
    Set ref_rng = ws_ref.range("A1")
    
    Dim Data()  As Byte
    Dim File    As Variant
    Dim Files   As Variant
    Dim Folder  As Object
    Dim Line    As Variant
    Dim lines   As Variant
    Dim key     As Variant
    Dim Keys    As Variant
    Dim path    As Variant

    Dim Text    As String
    Dim s       As Integer
    Dim t       As Integer
    Dim rng     As range
    Dim ws      As Variant
    Dim Wks     As Worksheet
    
    Dim linenum As String
    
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
    
    Dim test_unit As String
    Dim strline As String
    
    Dim output As String, d As Long, v As Integer
    Dim i As Long, j As Long, prev_x As Long, mi As Long
    Dim n As Long, l As Integer, b As Integer
    Dim x As Long, C As Long, o As Integer
    Dim total_line_count As Long
    Dim line_counter As Long
    Dim test_counter As Long
    Dim file_cnt As Integer
    Dim hashtag As Integer
    
    Dim TEST_FOUND As Boolean
    
    Dim LINENUM_COLLECTOR() As String
    Dim LimLine_Collector() As String
    
    Dim test As Variant
    Dim total_test As Integer
    
    Dim StartTime As Date
    Dim Per_File_Start As Date
    Dim EndTime As Date
    Dim Elapsed As Double
    Dim TimeRemaining As Double
    
    Dim percent_complete As Double
    
    Dim hours As Integer
    Dim minutes As Integer
    Dim seconds As Integer
    Dim rem_time As Variant
    
    Dim comma As Integer
    Dim backslash As Integer
    Dim teststr As Integer
    Dim tnum_line As String
    Dim TNUM_1ST As String
    'Dim Tnum_Subset As Double
       
    Dim I8_Selector As Integer
    Dim var_i As Integer
    Dim total_limlines As Integer
    Dim tbox_output As String
    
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
    
    PREV_DIRECTION = SEARCH_DIRECTION
    
    If parser_main.stop_at_find.value = False Then
       SUB_MATCH_UNITS = False 'disable even if it checked
    End If
    
    If other_options.line_jumping.value = True Then
        LINE_SKIP = True
    Else
        LINE_SKIP = False
    End If
    
    CANCELED_Displayed = False
        
    If parser_main.mode1_select.value = 0 Then MODE1_0 = True Else MODE1_0 = False
    If parser_main.mode1_select.value = 1 Then MODE1_1 = True Else MODE1_1 = False
    If parser_main.mode1_select.value = 2 Then MODE1_2 = True Else MODE1_2 = False
    If parser_main.mode1_select.value = 3 Then MODE1_3 = True Else MODE1_3 = False
    If parser_main.mode1_select.value = 4 Then MODE1_4 = True Else MODE1_4 = False
    If parser_main.mode1_select.value = 5 Then MODE1_5 = True Else MODE1_5 = False
    If parser_main.mode1_select.value = 6 Then MODE1_6 = True Else MODE1_6 = False
    If parser_main.mode1_select.value = "ALL" Then MODE1_ALL = True Else MODE1_ALL = False
    
    If parser_main.mode2_select.value = 0 Then MODE2_0 = True Else MODE2_0 = False
    If parser_main.mode2_select.value = 1 Then MODE2_1 = True Else MODE2_1 = False
    If parser_main.mode2_select.value = 2 Then MODE2_2 = True Else MODE2_2 = False
    If parser_main.mode2_select.value = 3 Then MODE2_3 = True Else MODE2_3 = False
    If parser_main.mode2_select.value = 4 Then MODE2_4 = True Else MODE2_4 = False
    If parser_main.mode2_select.value = 5 Then MODE2_5 = True Else MODE2_5 = False
    If parser_main.mode2_select.value = 6 Then MODE2_6 = True Else MODE2_6 = False
    If parser_main.mode2_select.value = "ALL" Then MODE2_ALL = True Else MODE2_ALL = False
    
    If parser_main.mode3_select.value = 0 Then MODE3_0 = True Else MODE3_0 = False
    If parser_main.mode3_select.value = 1 Then MODE3_1 = True Else MODE3_1 = False
    If parser_main.mode3_select.value = 2 Then MODE3_2 = True Else MODE3_2 = False
    If parser_main.mode3_select.value = 3 Then MODE3_3 = True Else MODE3_3 = False
    If parser_main.mode3_select.value = 4 Then MODE3_4 = True Else MODE3_4 = False
    If parser_main.mode3_select.value = 5 Then MODE3_5 = True Else MODE3_5 = False
    If parser_main.mode3_select.value = 6 Then MODE3_6 = True Else MODE3_6 = False
    If parser_main.mode3_select.value = "ALL" Then MODE3_ALL = True Else MODE3_ALL = False
    
    If parser_main.mode4_select.value = 0 Then MODE4_0 = True Else MODE4_0 = False
    If parser_main.mode4_select.value = 1 Then MODE4_1 = True Else MODE4_1 = False
    If parser_main.mode4_select.value = 2 Then MODE4_2 = True Else MODE4_2 = False
    If parser_main.mode4_select.value = 3 Then MODE4_3 = True Else MODE4_3 = False
    If parser_main.mode4_select.value = 4 Then MODE4_4 = True Else MODE4_4 = False
    If parser_main.mode4_select.value = 5 Then MODE4_5 = True Else MODE4_5 = False
    If parser_main.mode4_select.value = 6 Then MODE4_6 = True Else MODE4_6 = False
    If parser_main.mode4_select.value = "ALL" Then MODE4_ALL = True Else MODE4_ALL = False
    
    If parser_main.mode1_select.value = 0 Then Mode1 = "0"
    If parser_main.mode1_select.value = 1 Then Mode1 = "1"
    If parser_main.mode1_select.value = 2 Then Mode1 = "2"
    If parser_main.mode1_select.value = 3 Then Mode1 = "3"
    If parser_main.mode1_select.value = 4 Then Mode1 = "4"
    If parser_main.mode1_select.value = 5 Then Mode1 = "5"
    If parser_main.mode1_select.value = 6 Then Mode1 = "6"
    If parser_main.mode1_select.value = "ALL" Then Mode1 = "ALL"

    If parser_main.mode2_select.value = 0 Then Mode2 = "0"
    If parser_main.mode2_select.value = 1 Then Mode2 = "1"
    If parser_main.mode2_select.value = 2 Then Mode2 = "2"
    If parser_main.mode2_select.value = 3 Then Mode2 = "3"
    If parser_main.mode2_select.value = 4 Then Mode2 = "4"
    If parser_main.mode2_select.value = 5 Then Mode2 = "5"
    If parser_main.mode2_select.value = 6 Then Mode2 = "6"
    If parser_main.mode2_select.value = "ALL" Then Mode2 = "ALL"

    If parser_main.mode3_select.value = 0 Then Mode3 = "0"
    If parser_main.mode3_select.value = 1 Then Mode3 = "1"
    If parser_main.mode3_select.value = 2 Then Mode3 = "2"
    If parser_main.mode3_select.value = 3 Then Mode3 = "3"
    If parser_main.mode3_select.value = 4 Then Mode3 = "4"
    If parser_main.mode3_select.value = 5 Then Mode3 = "5"
    If parser_main.mode3_select.value = 6 Then Mode3 = "6"
    If parser_main.mode3_select.value = "ALL" Then Mode3 = "ALL"

    If parser_main.mode4_select.value = 0 Then Mode4 = "0"
    If parser_main.mode4_select.value = 1 Then Mode4 = "1"
    If parser_main.mode4_select.value = 2 Then Mode4 = "2"
    If parser_main.mode4_select.value = 3 Then Mode4 = "3"
    If parser_main.mode4_select.value = 4 Then Mode4 = "4"
    If parser_main.mode4_select.value = 5 Then Mode4 = "5"
    If parser_main.mode4_select.value = 6 Then Mode4 = "6"
    If parser_main.mode4_select.value = "ALL" Then Mode4 = "ALL"
    
    REM_FAIL = False
    BOGUS_LIMITS = False
    
    If parser_main.modeautodetect.value = True Then AUTODETECT_MODE = True Else AUTODETECT_MODE = False
    If other_options.sel_var_auto.value = True Then SEL_VAR_AUTO_DET = True Else SEL_VAR_AUTO_DET = False
    
    CUST_LINE_FILT_EN = True
    If other_options.custom_line_filter1.value = "" And _
        other_options.custom_line_filter2.value = "" And _
        other_options.custom_line_filter3.value = "" Then
        CUST_LINE_FILT_EN = False
    End If
     
    LEVEL2_SUB_EN = other_options.level2_sub.value
    LEVEL3_SUB_EN = other_options.level2_sub.value
     
    Nth = parser_main.Nth.value
    I8_Selector = parser_main.adpi_selector.value
    
    Call Check_Trial_Period
    If EXPIRED = True Then Exit Function 'added 1.0.2.0
    
    'Color formatting values
    linenum_color = RGB(19, 78, 117)
    tname_color = RGB(12, 84, 34)
    unit_color = RGB(12, 84, 34)
    ll_ul_color = RGB(104, 18, 104)
    vars_color = RGB(102, 9, 9)
    comments_color = RGB(81, 72, 1)
    
'    f = 0
'    test_item = ref_rng.Offset(f, 0).Value ' initialize loop
'    'store test list in an array
'    While test_item <> ""
'
'        test_item = ref_rng.Offset(f, 0).Value
'        If test_item <> "" Then
'            ReDim Preserve TEST_LIST(f)
'            TEST_LIST(f) = test_item
'            f = f + 1
'        End If
'
'    Wend
'
'    total_test = f + 1
'
'    If f = 0 Then
'        MsgBox "No test list found on the Referene Sheet! Please check.", vbCritical, "Notification"
'    End If
    
' ========== from main
    path = parser_main.dir_input
    
    ' Open the folder using it's path.
    With CreateObject("Shell.Application")
        Set Folder = .Namespace(path)
    End With

    ' Check that the folder exists.
    If Folder Is Nothing Then
        MsgBox path & " - Directory not found. Please select a valid directory where your LTX programs are located.", vbExclamation, "Directory ERROR"
        Exit Function
    End If

    ' Return all files, links, and folders in the folder.
    Set Files = Folder.Items

    ' Filter out only text files.
    Files.Filter 64, "*.txt;*.00;*.01;*.02;*.03;*.04;*.05;*.06;*.07;*.08;*.09;*.10;*.11;*.12;*.13;*.14;*.15;*.pm;*.pd;*.qc;*.ck"
        
    ' Step through each text file in the folder.
    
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
    
    'Remember time when macro starts
    StartTime = Now
    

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
        
        'if vbCrLf does not work
        If UBound(lines) < 10 Then
            lines = Split(Text, vbLf)
        End If
        
        If Check_If_LTX_Program(lines) = True Then
            total_line_count = total_line_count + UBound(lines) + 1
        End If
        
    Next File
    
    If LINE_SKIP = True Then
        tbox_output = vbCrLf & "***  " & Chr(34) & "GO TO Line Skipping" & Chr(34) & " option enabled." & vbCrLf & _
            "***  If some tests/limits are being jumped over/missed, then disable it in the " & vbCrLf & "***  " & Chr(34) & "Additional Settings" & Chr(34) & " menu via the green asterisk (" & Chr(34) & "*" & Chr(34) & ") button."
        Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
        DoEvents
    Else
        tbox_output = vbCrLf & "***  " & Chr(34) & "GO TO Line Skipping" & Chr(34) & " option disabled." & vbCrLf & _
            "***  If you want to simulate program jumps via GO TO command, then enable it in the " & vbCrLf & "***  " & Chr(34) & "Additional Settings" & Chr(34) & " menu via the green asterisk (" & Chr(34) & "*" & Chr(34) & ") button."
        Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
        DoEvents
    End If
    
    tbox_output = "Found a total of " & o & " file(s)."
    Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
    DoEvents
        
    'Call OptimizeCode_Begin
        
    o = 0
    For Each File In Files
        
        'Ensure that this is reset in each file
        If other_options.line_jumping.value = True Then
            LINE_SKIP = True
        Else
            LINE_SKIP = False
        End If
    
        MODE1_LINE = ""
        MODE2_LINE = ""
        MODE3_LINE = ""
        MODE4_LINE = ""
        PREV_VAR2DLOG = "" '1.1.7.2
        
        total_limlines = 0
        
        Per_File_Start = Now
        TOTAL_LIMITS = 0
            
        total_dlog_counter = 0
        n = 0
        x = 0
        C = 0
        d = 0
        MODE_FILTER_CNTR = 0 '2/28/19
        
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
        
        'color formatting
        Worksheets(ws.Name).range("A1:K1").Interior.Color = RGB(14, 97, 130)
        Worksheets(ws.Name).range("A1:K1").Font.Color = vbWhite
        
        Worksheets(ws.Name).range("A2:A1500").Font.Color = linenum_color
        Worksheets(ws.Name).range("C2:C1500").Font.Color = tname_color
        Worksheets(ws.Name).range("F2:F1500").Font.Color = unit_color
        Worksheets(ws.Name).range("G2:H1500").Font.Color = ll_ul_color
        Worksheets(ws.Name).range("I2:J1500").Font.Color = vars_color
        Worksheets(ws.Name).range("K2:K1500").Font.Color = comments_color
        
        If FIND_VAR_LIMS_MATCH = True Then
            rng.offset(-1, 10).value = "Remarks"
            rng.offset(-1, 8).value = "LL Variable Instances"
            rng.offset(-1, 9).value = "UL Variable Instances"
        Else
            rng.offset(-1, 8).value = "Remarks"
        End If
        
        range(cell_add).offset(-1, 0).EntireRow.Font.Bold = True
        
        Worksheets(ws.Name).Columns("A").ColumnWidth = 6.5
        Worksheets(ws.Name).Columns("B").ColumnWidth = 7
        Worksheets(ws.Name).Columns("C").ColumnWidth = 50
        Worksheets(ws.Name).Columns("D").ColumnWidth = 10.6
        Worksheets(ws.Name).Columns("E").ColumnWidth = 10.6
        Worksheets(ws.Name).Columns("F").ColumnWidth = 8
        Worksheets(ws.Name).Columns("G").ColumnWidth = 11.5
        Worksheets(ws.Name).Columns("H").ColumnWidth = 11.5
        Worksheets(ws.Name).Columns("I").ColumnWidth = 18
        Worksheets(ws.Name).Columns("J").ColumnWidth = 18
        Worksheets(ws.Name).Columns("K").ColumnWidth = 80
        ActiveWindow.Zoom = 80
        
        Call FreezeCell ' Freeze pane
        Application.GoTo ActiveSheet.range("A2"), True
        
        ' Read all of the text into a byte array.
        Open File.path For Binary Access Read As #1
            ReDim Data(LOF(1))
            Get #1, , Data
        Close #1
        
        ' Convert the byte array to a text string.
        Text = StrConv(Data, vbUnicode)
        
        ' Divide the text into individual lines using the carriage return and line feed characters.
        lines = Split(Text, vbCrLf)
        
        If UBound(lines) < 10 Then
            
            lines = Split(Text, vbLf)
            
        End If
        
        'if still less than 10 lines
        If UBound(lines) < 10 Then
            
            Post parser_main.output_log, vbCrLf & "NOTE: Your file '" & File & "' doesn't seem to have any line feeds or not a valid LTX program!" & vbCrLf & _
                "Copy your program to Wordpad then save it back to a '*.txt' file." & vbCrLf, False
            
            deletedatasheet (File)
            'Exit Function
            GoTo NEXT_FILE
            
        End If
        
        If Check_If_LTX_Program(lines) = False Then
            deletedatasheet (File)
            Post parser_main.output_log, vbCrLf & "NOTE: Your file '" & File & "' doesn't seem to be a valid LTX program! Parsing skipped." & vbCrLf, False
            GoTo NEXT_FILE
        End If

'############# Look for each test on the entire program ################
'        For Each test In TEST_LIST
        
            TEST_FOUND = False
            
            'LOG LOG LOG LOG
            tbox_output = "Parsing file '" & File & "', (" & o + 1 & " of " & file_cnt & ")."
            Post parser_main.output_log, vbCrLf & tbox_output, False
            o = o + 1
            DoEvents
            
            'END END END of LOG
            
'ADPI/STA CLARA FORMAT
            Call Extract_Limits_from_Array(I8_Selector, lines)
            
            If IsVarArrayEmpty(VAR_S) = False Then Erase VAR_S ' clear contents
            If IsVarArrayEmpty(FILTERED_TNUMS) = False Then Erase FILTERED_TNUMS
            If AUTODETECT_MODE = True Then Call Auto_Detect_Modes(lines) '3/1/19
            If SEL_VAR_AUTO_DET = True Then Call Detect_Lim_Selectors(lines) '1.0.1.6
            
            'Message - Prescan
            tbox_output = "Searching/pre-loading SUBs pointed by MODEs and variables..."
            Post parser_main.output_log, vbCrLf & tbox_output, False
            DoEvents
            
            For x = 0 To UBound(lines)
                'mark subs not needed - 1.0.4.4
                Line = Trim(lines(x))
                              
                parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                                    & " - Pre-scanning [line: (" & x + 1 & ") of " & UBound(lines) + 1 & "]"
                If (x Mod 200 = 0) Then
                    DoEvents
                End If
                
                If Line <> "" Then
                    'added to mark subs not needed 2/28/19
                    If AUTODETECT_MODE = True Then
                        If InStr(1, Line, " MODE") > 0 And InStr(1, Line, " GO ") > 0 And (InStr(1, Line, " SUB ") > 0 Or InStr(1, Line, " TO ") > 0) Then
                            Call Mode_Filter_Start(Line, lines)
                        End If
                    End If
                    
                    If IsVarArrayEmpty(VAR_S) = False Then
                        For var_i = 0 To UBound(VAR_S)
                            If InStr(1, Line, VAR_S(var_i)) > 0 And VAR_S(var_i) <> "" And InStr(1, Line, " GO ") > 0 And (InStr(1, Line, " SUB ") > 0 Or InStr(1, Line, " TO ") > 0) Then
                                Call Custom_Var_Filter_Start(Line, lines)
                            End If
                        Next var_i
                    End If
                    
                    If AUTODETECT_MODE = True Or SEL_VAR_AUTO_DET = True Then
                        Call Mark_Lines_ON_func(Line, lines)
                    End If
                    
                    '1.1.2.8
                    Call Read_Data_Array(Line, lines, x)
                    
                    '1.1.3.0
                    Call Load_Vars_with_TNUMs(Line, lines, x)
                    
                    '1.1.4.0 - load subs that are not conditional
                    If InStr(1, Line, " IF") = 0 And InStr(1, Line, " THEN ") = 0 And (InStr(1, Line, " GO ") > 0 Or InStr(1, Line, " SUB ") > 0) And x < 150 Then
                        Call Load_Subs(Line, lines)
                    End If
                
                End If
                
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
                
            Next x
            
            'Message - Post Scan
            tbox_output = " - Done."
            Post parser_main.output_log, tbox_output, False
            DoEvents
            
            ' Step through each line of text.
            For x = 0 To UBound(lines)
                          
                'remove any leading and trailing spaces
                'test = Trim(test)
                LINENUM_DUPLICATE = False
                               
                VAR2DLOG_MODDED = False
                LIM_INDEX = 0
                linenum = ""
                
                'test = LIMITS_DATA_ARR(0, 1)
                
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
                
                'Skip line when linenum is marked/filtered line number - 1.1.4.0
                If LINE_SKIP = True Then
                    linenum = Trim(Get_LineNum(Line))
                    If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
                        For mi = 0 To UBound(FILTERED_TNUMS)
                            If linenum <> "" Then
                                If FILTERED_TNUMS(mi) = linenum Then
                                    'Skip
                                    GoTo NEXT_TEST
                                End If
                            End If
                        Next mi
                    End If
                End If
                
                'Detect if the entire line is commented out
                'Do not bother if the line is a comment to save time
                s = InStr(1, Line, " REM")
                t = InStr(1, Line, "\")
                
                If s > 0 And t = 0 And s < 13 Then ' 13 chars after REM
                    COMMENT_FLAG = True
                Else
                    COMMENT_FLAG = False
                End If
                
                'If COMMENT_FLAG = False And test <> "" Then
                If COMMENT_FLAG = False Then
               
                    Call Custom_Line_Filter(Line, strline) '1.0.1.0 - remove lines with the specified filter string (other options)
                    Line = strline
                    
                    'Check if line contaings "DLOG"
                    Check_Line_If_Dlog (Line)
                    
                    '1.1.2.7
                    Call Reduce_Spaces(Line, strline)
                    Line = strline
                    
                    'TNUM ONLY
                    
                    'Line = "10000 TEST # TNUM+1 \ REM VL2 RISE GONOGO,SEL=VCC,VCC=3.3V" '- debug only
                    
                    comma = InStr(1, Line, ",")
                    backslash = InStr(1, Line, "\")
                    teststr = InStr(1, Line, "TEST #")
                    If teststr > 0 Then
                        tnum = "" 'clear everytime "TEST #" is found
                        If (comma > backslash And backslash <> 0) Or (comma = 0 And backslash > 0) Then
                            'Trim until the \ REM
                            REM_Check (Line)
                            For s = 0 To UBound(VALID_STR)
                                If VALID_STR(s) <> "" Then
                                hashtag = InStr(1, VALID_STR(s), "TEST #")
                                    If hashtag > 0 Then
                                        tnum_line = Trim(Mid(VALID_STR(s), hashtag + 6, Len(VALID_STR(s)) - hashtag - 5))
                                    End If
                                    If IsNumeric(tnum_line) = True Then
                                        tnum = tnum_line
                                        Tnum_Subset = 0
                                        GoTo JUMP
                                    Else
                                        tnum = Validate_Tnum(tnum_line)
                                        GoTo JUMP
                                    End If
                                End If
                            Next s
                            'If (Strip(Getstring(tnum_line, "# "), True)) <> "" And teststr > 0 Then
                            '    tnum = Strip(Getstring(tnum_line, "# "), True)
                            '    Tnum_Subset = 0
                            '    'Rng.Offset(n, col_tnum).Value = tnum1
                            'End If
                        ElseIf comma = 0 And backslash = 0 Then
                            s = InStr(1, Line, "#")
                            tnum_line = Mid(Line, s + 1, Len(Line) - s)
                            tnum = Trim(tnum_line)
                            Tnum_Subset = 0
                            'Rng.Offset(n, col_tnum).Value = ""
                        ElseIf comma > 0 And backslash = 0 Then '1.0.9.9
                            s = InStr(1, Line, "#")
                            t = InStr(1, Line, """")
                            If t > 0 And t > s Then
                                'remove the test name
                                tnum_line = Mid(Line, s + 1, Len(Line) - (s + 1 + Len(Line) - t + 1))
                                If Mid(tnum_line, Len(tnum_line), 1) = "," Then tnum_line = Replace(tnum_line, ",", "")
                                tnum = Trim(tnum_line)
                                Tnum_Subset = 0
                            End If
                        ElseIf comma > 0 And backslash = 0 Then '1.0.9.9
                            s = InStr(1, Line, "#")
                            t = InStr(1, Line, """")
                            If t > 0 And t > s Then
                                'remove the test name
                                tnum_line = Mid(Line, s + 1, Len(Line) - (s + 1 + Len(Line) - t + 1))
                                If Mid(tnum_line, Len(tnum_line), 1) = "," Then tnum_line = Replace(tnum_line, ",", "")
                                tnum = Trim(tnum_line)
                                Tnum_Subset = 0
                            End If
                            'Rng.Offset(n, col_tnum).Value = ""
                        End If
                        ' "+" character detected prior REM so probably tnum is a variable
                        's = InStr(1, Line, "+")
                        'If s > 0 And s < backslash Then
                        '    tnum = ""
                        'End If
                        
                        If teststr > backslash And backslash <> 0 And tnum = "" Then
                            Call REM_Check(Line)
                            For s = 0 To UBound(VALID_STR)
                                If InStr(1, VALID_STR(s), "TEST #") > 0 Or InStr(1, VALID_STR(s), "TEST  #") > 0 Then
                                    If InStr(1, VALID_STR(s), ",") > 0 Then VALID_STR(s) = Mid(VALID_STR(s), 1, InStr(1, VALID_STR(s), ",") - 1)
                                    tnum = Trim(Mid(VALID_STR(s), InStr(1, VALID_STR(s), "#") + 1, Len(VALID_STR(s)) - (InStr(1, VALID_STR(s), "#"))))
                                    TNUM_1ST = ""
                                    Tnum_Subset = 0 'still reset since a valid tnum is found although in a fmla
                                    Exit For
                                End If
                            Next s
                        End If
JUMP:
                    End If
                    'END OF TNUM
                                        
'                    'added to mark subs not needed 2/28/19
'                    If InStr(1, Line, " MODE") > 0 And InStr(1, Line, " GO ") > 0 And InStr(1, Line, " SUB ") > 0 Then
'                        Call Mode_Filter_Start(Line, lines)
'                    End If
                    
'                    'mark subs not needed - 1.0.4.4
'                    If IsVarArrayEmpty(VAR_S) = False Then
'                        For var_i = 0 To UBound(VAR_S)
'                            If InStr(1, Line, VAR_S(var_i)) > 0 And InStr(1, Line, " GO ") > 0 And InStr(1, Line, " SUB ") > 0 Then
'                                Call Custom_Var_Filter_Start(Line, lines)
'                            End If
'                        Next var_i
'                    End If

                    'If s > 0 And s < Len(Line) And CURR_LINE_DLOG = True Then
                    If CURR_LINE_DLOG = True Then
                        
                        DLOG_LINE = Line
                        linenum = Trim(line_num)
                        
                        '1.1.0.9
                        dlog_linenum = Get_LineNum(Line)
                        
                        'If linenum = "12090" Then
                        '    Debug.Print ""
                        'End If
                        
                        l = 0
                        If C > 0 Then
                            For j = 0 To UBound(LINENUM_COLLECTOR)
                                If linenum = LINENUM_COLLECTOR(j) Then
                                    l = l + 1
                                End If
                                If l > 0 Then ' means that line num is already present
                                    LINENUM_DUPLICATE = True
                                Else
                                    LINENUM_DUPLICATE = False
                                End If
                            Next j
                        End If
                        
                        '1.1.2.0 - if DLOG line is conditional, the limits can be reused.
                        l = InStr(1, Line, " IF ")
                        b = InStr(1, Line, " THEN ")
                        v = InStr(1, Line, " DLOG ")
                        If (l <> 0 And b <> 0 And v <> 0) Then
                            If (l < b And b < v) Then
                                CONDITIONAL_DLOG = True
                            End If
                        Else
                            CONDITIONAL_DLOG = False
                        End If
                        
                        Call Search_For_Lim_Lines(Line, x, lines)
                        
                        '1.1.3.4
                        If LIM_LINE = "" And LIM_INDEX = 0 Then
                            Call Search_For_2nd_Var2dlog(lines, x)
                        End If
                        
                        l = 0
                        LIMLINE_DUPLICATE = False
                        If d > 0 And LIM_LINE <> "" Then
                            For j = 0 To UBound(LimLine_Collector)
                                If Trim(Get_LineNum(LIM_LINE)) = LimLine_Collector(j) Then
                                    l = l + 1
                                End If
                                If l > 0 Then ' means that line num is already present
                                    LIMLINE_DUPLICATE = True
                                Else
                                    LIMLINE_DUPLICATE = False
                                End If
                            Next j
                            If PREV_VAR2DLOG <> CURR_VAR2DLOG Then LIMLINE_DUPLICATE = False ' 1.1.7.2
                        End If
                                               
                        'Blank the limit line if it was already used in previous tests
                        If LIMLINE_DUPLICATE = True And SUB_LINES_INDEX = 0 And CONDITIONAL_DLOG = False Then LIM_LINE = ""
                        
                        '1.1.2.5 - Blank LIM_LINE if Dlog is conditional and was blanked by mode filter
                        If CONDITIONAL_DLOG = True And DLOG_LINE = "" Then LIM_LINE = ""
                        
                        '1.0.8.7 - loop detection
                        If LIMLINE_DUPLICATE = True Or (LIM_LINE = "" And LIM_INDEX = 0) Then '1.1.3.9 - added lim_index
                            If Is_Within_Loop(lines, x, VAR2DLOG_COMMENT, LIMLINE_DUPLICATE) = True Then
                                LIMLINE_DUPLICATE = False
                                Call Search_For_Lim_Lines(Line, x, lines) ' make another search
                            End If
                        End If
                        
                        'If LIM_INDEX = 0 And LINENUM_DUPLICATE = False And DLOG_LINE <> "" Then
                        If LIM_INDEX = 0 And LINENUM_DUPLICATE = False Then
                        
                            Call Mode_Filter(LIM_LINE, LIM_LINE)
                            
                            If LIM_LINE <> "" Then
                            
                                'Call Remove_Extra_Mode_Conditions(LIM_LINE, LIM_LINE) ' removed on 1.0.1.1
                                
                                s = InStr(1, LIM_LINE, " OR ")
                                t = InStr(1, LIM_LINE, " AND ")
                                If s > 0 And t = 0 Then
                                    UTL = Trim(Getstring(LIM_LINE, ">"))
                                    LTL = Trim(Getstring(LIM_LINE, "<"))
                                ElseIf t > 0 And s = 0 Then
                                    UTL = Trim(Getstring(LIM_LINE, "<"))
                                    LTL = Trim(Getstring(LIM_LINE, ">"))
                                Else 'default
                                    UTL = Trim(Getstring(LIM_LINE, ">"))
                                    LTL = Trim(Getstring(LIM_LINE, "<"))
                                End If

                                LIM_LINE_COMM = LIM_LINE
                                
                                test_unit = UNIT2DLOG
                                UTL_Val = CStr(Evaluate(Convert_Units(UTL, UNIT2DLOG)))
                                LTL_Val = CStr(Evaluate(Convert_Units(LTL, UNIT2DLOG)))
                                
                                If InStr(1, UTL_Val, "Error") > 0 Then
                                    UTL_Val = Strip(UTL, True)
                                End If
                                If InStr(1, LTL_Val, "Error") > 0 Then
                                    LTL_Val = Strip(LTL, True)
                                End If
                                
                                '1.0.5.5
                                If IsNumeric(tnum) = False And tnum <> "" Then tnum = Validate_Tnum(tnum)
                                'Write decimals on test numbers A LA LTX datalog
                                tnum = Autofill_Tnums(tnum)
                                rng.offset(n, col_tnum).NumberFormat = "@"
                                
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
                                                                
                                If FIND_VAR_LIMS_MATCH = True Then
                                    '2nd level of substitution 1.0.0.5
                                    If LEVEL2_SUB_EN = True Then
                                        If InStr(1, LTL_Val, "'=") > 0 Then
                                            LIM_VARS_INDEX = 0 'reset
                                            LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                            Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                            LTL_Val = LTL_Val1
                                            LTL_Val1 = ""
                                            LTL_unit1 = ""
                                        End If
                                        
                                        If InStr(1, UTL_Val, "'=") > 0 Then
                                            LIM_VARS_INDEX = 0 'reset
                                            UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                            Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                            UTL_Val = UTL_Val1
                                            UTL_Val1 = ""
                                            UTL_unit1 = ""
                                        End If ' end of 2nd level
                                    End If
                                    
                                    '3rd level of substitution
                                    If LEVEL3_SUB_EN = True Then
                                        If InStr(1, LTL_Val, "'=") > 0 Then
                                            LIM_VARS_INDEX = 0 'reset
                                            LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                            Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                            LTL_Val = LTL_Val1
                                            LTL_Val1 = ""
                                            LTL_unit1 = ""
                                        End If
    
                                        If InStr(1, UTL_Val, "'=") > 0 Then
                                            LIM_VARS_INDEX = 0 'reset
                                            UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                            Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                            UTL_Val = UTL_Val1
                                            UTL_Val1 = ""
                                            UTL_unit1 = ""
                                        End If ' end of 3rd level
                                    End If

                                End If
                                
                                Call Assess_Comments
                                Call Gen_Tname_Comment
                                
                                'Collect linenumbers to check for redundancy
                                ReDim Preserve LINENUM_COLLECTOR(C)
                                LINENUM_COLLECTOR(C) = linenum
                                C = C + 1
                                
                                'Collect limit line numbers to check for redundancy
                                ReDim Preserve LimLine_Collector(d)
                                LimLine_Collector(d) = Trim(Get_LineNum(LIM_LINE))
                                total_limlines = total_limlines + 1
                                d = d + 1
                                
                                '1.1.2.1 - erase contents of limline collector after certain #
                                'too many items in array may cause slow down if there's many parameters
                                If UBound(LimLine_Collector) > 20 And IsVarArrayEmpty(LimLine_Collector) = False Then
                                    Erase LimLine_Collector
                                    d = 0 'reset indexing
                                End If
                                
                                'Remove application error when "<>" is encountered on the limits
                                If InStr(1, UTL_Val, "<") <> 0 Or InStr(1, UTL_Val, ">") <> 0 Then
                                    UTL_Val = ""
                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                End If
                                
                                If InStr(1, LTL_Val, "<") <> 0 Or InStr(1, LTL_Val, ">") <> 0 Then
                                    LTL_Val = ""
                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                End If
                           
                                'Gray out cells of limits using "<>"
                                If (UTL_Val = LTL_Val) And UTL_Val <> "" Then
                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                End If
                                
                                'Highlight limits if LTL > UTL
                                BOGUS_LIMITS = False
                                If IsNumeric(LTL_Val) = True And IsNumeric(UTL_Val) = True Then
                                    If Evaluate(LTL_Val) > Evaluate(UTL_Val) Then
                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 38
                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 38
                                        'rng.Offset(n, col_ll_val).AddComment Text:="Lower limit is greater than the upper limit. Please check program conditions."
                                        'rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                        BOGUS_LIMITS = True
                                        Comments = "Please check the limit condition, looks like it will never FAIL!."
                                    End If
                                Else
                                    BOGUS_LIMITS = False
                                End If
                                
                                Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7
                                
                                rng.offset(n, col_linenum).value = linenum
                                rng.offset(n, col_tnum).value = tnum
                                rng.offset(n, col_tname).NumberFormat = "@"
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
                                
                                GoTo NEXT_TEST ' exit line loop
                            
                            ElseIf DLOG_LINE <> "" Then ' just write the dlog name without the limits
                                
                                test_unit = UNIT2DLOG
                                
                                Call Assess_Comments
                                Call Gen_Tname_Comment
                                
                                'Collect linenumbers to check for redundancy
                                ReDim Preserve LINENUM_COLLECTOR(C)
                                LINENUM_COLLECTOR(C) = linenum
                                C = C + 1
                                
                                'Write decimals on test numbers A LA LTX datalog
                                '1.0.5.5
                                If IsNumeric(tnum) = False And tnum <> "" Then tnum = Validate_Tnum(tnum)
                                
                                tnum = Autofill_Tnums(tnum)
                                rng.offset(n, col_tnum).NumberFormat = "@"
                                
                                rng.offset(n, col_linenum).value = linenum
                                rng.offset(n, col_tnum).value = tnum
                                rng.offset(n, col_tname).NumberFormat = "@"
                                rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                    rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                    rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                'rng.Offset(n, col_ul_val).Value = UTL_Val
                                'rng.Offset(n, col_ll_val).Value = LTL_Val
                                'If UTL_Val <> "" And UTL_note <> "" Then
                                '    rng.Offset(n, col_ul_val).AddComment Text:=UTL_note
                                '    rng.Offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                'End If
                                'If LTL_Val <> "" And LTL_note <> "" Then
                                '    rng.Offset(n, col_ll_val).AddComment Text:=LTL_note
                                '    rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                'End If
                                rng.offset(n, col_unit).value = test_unit
                                'rng.Offset(n, col_ul).Value = UTL
                                'rng.Offset(n, col_ll).Value = LTL
            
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
                                
                                GoTo NEXT_TEST ' exit line loop
                                
                            End If
                        
                        'ElseIf LIM_INDEX > 0 And LINENUM_DUPLICATE = False And DLOG_LINE <> "" Then
                        ElseIf LIM_INDEX > 0 Then
                        
                            For i = UBound(LIM_LINE_ARR2) To LBound(LIM_LINE_ARR2) Step -1 'reversed logging - 1.0.5.4
                            
                                l = 0
                                LIMLINE_DUPLICATE = False
                                If d > 0 And LIM_LINE_ARR2(i) <> "" Then
                                    For j = 0 To UBound(LimLine_Collector)
                                        If Trim(Get_LineNum(LIM_LINE_ARR2(i))) = LimLine_Collector(j) Then
                                            l = l + 1
                                        End If
                                        If l > 0 Then ' means that line num is already present
                                            LIMLINE_DUPLICATE = True
                                        Else
                                            LIMLINE_DUPLICATE = False
                                        End If
                                    Next j
                                    If PREV_VAR2DLOG <> CURR_VAR2DLOG Then LIMLINE_DUPLICATE = False ' 1.1.7.2
                                End If
                                
                                '1.1.2.0 - if DLOG line is conditional, the limits can be reused.
'                                l = InStr(1, Line, " IF ")
'                                b = InStr(1, Line, " THEN ")
'                                v = InStr(1, Line, " DLOG ")
'                                If l <> 0 And b <> 0 And v <> 0 Then
'                                    If l < b And b < v Then
'                                        CONDITIONAL_DLOG = True
'                                    End If
'                                Else
'                                    CONDITIONAL_DLOG = False
'                                End If - commented out on 1.1.2.7 since this is already called before
                                
                                'Blank the limit line if it was already used in previous tests
                                If LIMLINE_DUPLICATE = True And SUB_LINES_INDEX = 0 And CONDITIONAL_DLOG = False Then LIM_LINE_ARR2(i) = ""
                                
                                '1.1.2.5 - Blank LIM_LINE if Dlog is conditional and was blanked by mode filter
                                If CONDITIONAL_DLOG = True And DLOG_LINE = "" Then LIM_LINE_ARR2(i) = ""
                            
                                Call Mode_Filter(CStr(LIM_LINE_ARR2(i)), output)
                                
                                LIM_LINE_ARR2(i) = output
                                
                                LIM_LINE_COMM = LIM_LINE_ARR2(i)
                                
                                If LIM_LINE_ARR2(i) <> "" Then
                                
                                    'Call Remove_Extra_Mode_Conditions(CStr(LIM_LINE_ARR2(i)), output) 'removed 1.0.1.1
                                    
                                    LIM_LINE_ARR2(i) = output

                                    s = InStr(1, LIM_LINE_ARR2(i), " OR ")
                                    t = InStr(1, LIM_LINE_ARR2(i), " AND ")
                                    If s > 0 And t = 0 Then
                                        UTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                        LTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                    ElseIf t > 0 And s = 0 Then
                                        UTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                        LTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                    Else 'default
                                        UTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                        LTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                    End If
                                    
                                    'Parameter Unit
                                    'UTL_unit = Strip(UTL, False)
                                    'LTL_unit = Strip(LTL, False)
                                    
                                    'UTL_Val = Strip(UTL, True)
                                    'LTL_Val = Strip(LTL, True)
                                    
                                    test_unit = UNIT2DLOG
                                    UTL_Val = CStr(Evaluate(Convert_Units(UTL, UNIT2DLOG)))
                                    LTL_Val = CStr(Evaluate(Convert_Units(LTL, UNIT2DLOG)))
                                    
                                    If InStr(1, UTL_Val, "Error") > 0 Then
                                        UTL_Val = Strip(UTL, True)
                                    End If
                                    If InStr(1, LTL_Val, "Error") > 0 Then
                                        LTL_Val = Strip(LTL, True)
                                    End If
                                    
                                    'Write decimals on test numbers A LA LTX datalog
                                    'If PREV_DLOG_LINE <> DLOG_LINE And linenum <> PREV_LINE_NUM Then
                                    If linenum <> PREV_LINE_NUM Then
                                        tnum = Autofill_Tnums(tnum)
                                        PREV_TNUM = tnum
                                    Else
                                        tnum = PREV_TNUM
                                    End If
                                    rng.offset(n, col_tnum).NumberFormat = "@"
                                    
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
                                
                                    If FIND_VAR_LIMS_MATCH = True Then
                                        '2nd level of substitution 1.0.0.5
                                        If LEVEL2_SUB_EN = True Then
                                            If InStr(1, LTL_Val, "'=") > 0 Then
                                                LIM_VARS_INDEX = 0 'reset
                                                LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                LTL_Val = LTL_Val1
                                                LTL_Val1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If InStr(1, UTL_Val, "'=") > 0 Then
                                                LIM_VARS_INDEX = 0 'reset
                                                UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                UTL_Val = UTL_Val1
                                                UTL_Val1 = ""
                                                UTL_unit1 = ""
                                            End If ' end of 2nd level
                                        End If
                                        
                                        '3rd level of substitution
                                        If LEVEL3_SUB_EN = True Then
                                            If InStr(1, LTL_Val, "'=") > 0 Then
                                                LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                LTL_Val = LTL_Val1
                                                LTL_Val1 = ""
                                                LTL_unit1 = ""
                                            End If
    
                                            If InStr(1, UTL_Val, "'=") > 0 Then
                                                UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                UTL_Val = UTL_Val1
                                                UTL_Val1 = ""
                                                UTL_unit1 = ""
                                            End If ' end of 3rd level
                                        End If
                                    End If

                                    Call Assess_Comments
                                    Call Gen_Tname_Comment
                                    
                                    'Collect linenumbers to check for redundancy
                                    ReDim Preserve LINENUM_COLLECTOR(C)
                                    LINENUM_COLLECTOR(C) = linenum
                                    C = C + 1
                                    
                                    'Collect limit line numbers to check for redundancy
                                    ReDim Preserve LimLine_Collector(d)
                                    LimLine_Collector(d) = Trim(Get_LineNum(LIM_LINE_ARR2(i)))
                                    total_limlines = total_limlines + 1
                                    d = d + 1
                                    
                                    '1.1.2.1 - erase contents of limline collector after certain #
                                    'too many items in array may cause slow down if there's many parameters
                                    If UBound(LimLine_Collector) > 20 And IsVarArrayEmpty(LimLine_Collector) = False Then
                                        Erase LimLine_Collector
                                        d = 0 'reset indexing
                                    End If
                                    
                                    PREV_DLOG_LINE = DLOG_LINE
                                    PREV_LINE_NUM = linenum
                                    
                                                                        
                                    If InStr(1, LTL_Val, "<") <> 0 Or InStr(1, LTL_Val, ">") <> 0 Then
                                        LTL_Val = ""
                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                    End If
                                    
                                    'Gray out cells of limits using "<>"
                                    If (UTL_Val = LTL_Val) And UTL_Val <> "" Then
                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                    End If
                                    
                                    '1.1.1.8 - blank limit if FAIL command is commented out
                                    If x > 1 Then
                                        'If InStr(1, lines(x - 1), " REM FAIL") <> 0 then
                                        If (InStr(1, lines(x - 1), " REM FAIL") <> 0 Or InStr(1, lines(x - 2), " REM FAIL") <> 0 Or InStr(1, lines(x - 1), " REMFAIL") <> 0 Or InStr(1, lines(x - 2), " REMFAIL") <> 0) _
                                            And InStr(1, LIM_LINE_ARR2(i), "GO TO") <> 0 Then '1.1.3.8
                                            'LIM_LINE_ARR2(i) = ""
                                            LTL_Val = ""
                                            UTL_Val = ""
                                            REM_FAIL = True
                                            Comments = "FAIL command was commented out, hence limits are irrelevant."
                                        Else
                                            REM_FAIL = False
                                        End If
                                    End If
                                    
                                    'Highlight limits if LTL > UTL
                                    BOGUS_LIMITS = False
                                    If IsNumeric(LTL_Val) = True And IsNumeric(UTL_Val) = True Then
                                        If Evaluate(LTL_Val) > Evaluate(UTL_Val) Then
                                            rng.offset(n, col_ll_val).Interior.ColorIndex = 38
                                            rng.offset(n, col_ul_val).Interior.ColorIndex = 38
                                            'rng.Offset(n, col_ll_val).AddComment Text:="Lower limit is greater than the upper limit. Please check program conditions."
                                            'rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            BOGUS_LIMITS = True
                                            Comments = "Please check the limit condition, looks like it will never FAIL!."
                                        End If
                                    Else
                                        BOGUS_LIMITS = False
                                    End If
                                    
                                    Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7

                                    rng.offset(n, col_linenum).value = linenum
                                    rng.offset(n, col_tnum).value = tnum
                                    rng.offset(n, col_tname).NumberFormat = "@"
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
                                    s = InStr(1, LIM_LINE_ARR2(i), "GO TO") + InStr(1, LIM_LINE_ARR2(i), "GO  TO") + InStr(1, LIM_LINE_ARR2(i), "GO   TO")
                                    If InStr(1, LIM_LINE_ARR2(i), linenum) > 0 And s > 0 Or IN_BETWEEN_LINES = True Or _
                                        (InStr(1, LIM_LINE_ARR2(i), Trim(Get_LineNum(lines(x - 1)))) > 0 _
                                        And x > 1 And InStr(1, lines(x - 1), " REM") > 0 _
                                        And InStr(1, lines(x - 1), " FAIL") = 0 And (InStr(1, lines(x - 1), " GO TO") = 0 Or InStr(1, lines(x - 1), " THEN GO TO") > 0)) Then  'checking if the conditions go to the dlog line number
                                        'rng.Offset(n, col_comms).Value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                        If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                    ElseIf SUB_LINES_INDEX > 0 And s > 0 Then 'checking if the conditions go to the dlog line number
                                        If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                        'rng.Offset(n, col_comms).Value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                    ElseIf InStr(1, LIM_LINE_ARR2(i), "THEN FAIL") > 0 Or InStr(1, LIM_LINE_ARR2(i), "THEN  FAIL") > 0 Then
                                        'rng.Offset(n, col_comms).Value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                        If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                    End If
                                    
                                    If UBound(LIM_LINE_ARR2) > 0 Then
                                        rng.offset(n, col_tname).Interior.ColorIndex = 20
                                        rng.offset(n, col_tnum).Interior.ColorIndex = 20
                                        rng.offset(n, col_linenum).Interior.ColorIndex = 20
                                        rng.offset(n, col_comms).Interior.ColorIndex = 20
                                    End If
                
                                    'rng.Offset(n, col_comms).Value = Comments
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
                                    
                                    '1.1.0.9
                                    dlog_linenum = ""
                                    GOTO_LINENUM = ""
                                    LIM_LINENUM = ""
                
                                    Call Clean_up_vars 'clear limit vars
                                
                                Else ' just write the dlog name
                                    
                                    Call Assess_Comments
                                    Call Gen_Tname_Comment
                                    test_unit = UNIT2DLOG
                                    
                                    'Write decimals on test numbers A LA LTX datalog
                                    tnum = Autofill_Tnums(tnum)
                                    rng.offset(n, col_tnum).NumberFormat = "@"
                                
                                    'Collect linenumbers to check for redundancy
                                    ReDim Preserve LINENUM_COLLECTOR(C)
                                    LINENUM_COLLECTOR(C) = linenum
                                    C = C + 1

                                    rng.offset(n, col_linenum).value = linenum
                                    rng.offset(n, col_tnum).value = tnum
                                    rng.offset(n, col_tname).NumberFormat = "@"
                                    rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                        rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                        rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                    rng.offset(n, col_unit).value = test_unit
                                    rng.offset(n, col_comms).value = Comments
                                    
                                    n = n + 1 'advance to next row
                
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
                                            
                            Next i
                            
                            ' 1.0.15 - clear vars after looping into lims array
                            DLOG_LINE_COMM = ""
                            VAR2DLOG_COMMENT = ""
                            
                            total_dlog_counter = total_dlog_counter + 1
                            
                            GoTo NEXT_TEST ' exit line loop
                        
                        End If
                        
                    End If
                
                End If 'comment_flag = false
'Next Line
NEXT_TEST:
            'Next x
            '1.1.7.2
            PREV_VAR2DLOG = CURR_VAR2DLOG
       
            'Scroll down everytime the view is filled.
            ActiveSheet.Cells(ActiveSheet.Rows.count, Selection.Column).End(xlUp).Select
            
            line_counter = line_counter + 1
            percent_complete = (line_counter / total_line_count) * 100
            'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " - Overall Progress: " & CInt(percent_complete) & "%"
            'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " ETR: " & Format(TimeRemaining, "hh:mm:ss")
            parser_main.progress_bar.Width = (line_counter / total_line_count) * 365
            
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
        
        Worksheets(ws.Name).range("A:Z").Columns.AutoFit
        Worksheets(ws.Name).Columns("I").ColumnWidth = 50
        Worksheets(ws.Name).Columns("J").ColumnWidth = 50
        Worksheets(ws.Name).Columns("D").ColumnWidth = 10
        Worksheets(ws.Name).Columns("E").ColumnWidth = 10
        Worksheets(ws.Name).Columns("G").ColumnWidth = 10
        Worksheets(ws.Name).Columns("H").ColumnWidth = 10
        
'        If UBound(lines) < 10 Then
'
'            Post parser_main.output_log, vbCrLf & "NOTE: Your program '" & File & "' doesn't seem to have any line feeds!" & vbCrLf & _
'                "Copy your program to Wordpad or Notepad++ then save it back to a '*.txt' file." & vbCrLf, False
'
'        End If

        'log user activity into file to monitor app usage
'        x = 0
'        If IsVarArrayEmpty(LimLine_Collector) = False Then
'            For i = 0 To UBound(LimLine_Collector)
'                If LimLine_Collector(i) <> "" Then
'                    x = x + 1
'                End If
'            Next i
'        End If
        'Call log_user(File, CStr(Format((Now - Per_File_Start), "hh:mm:ss")), CStr(total_dlog_counter), "No Reference", CStr(x), CStr(UBound(lines) + 1))
        Call log_user(File, CStr(Format((Now - Per_File_Start), "hh:mm:ss")), CStr(total_dlog_counter), "No Reference", CStr(total_limlines), CStr(UBound(lines) + 1))
        
        'Clear line number collector for next file.
        If IsVarArrayEmpty(LINENUM_COLLECTOR) = False Then
'            For i = 0 To UBound(LINENUM_COLLECTOR)
'                LINENUM_COLLECTOR(i) = ""
'            Next i
             Erase LINENUM_COLLECTOR
        End If
              
        If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
'            For i = 0 To UBound(FILTERED_TNUMS)
'                FILTERED_TNUMS(i) = ""
'            Next i
            Erase FILTERED_TNUMS
        End If
        
        'Clear line number collector for next file.
        If IsVarArrayEmpty(LimLine_Collector) = False Then
'            For i = 0 To UBound(LimLine_Collector)
'                LimLine_Collector(i) = ""
'            Next i
            Erase LimLine_Collector
        End If
        
        For i = 0 To UBound(LIMITS_DATA_ARR)
            LIMITS_DATA_ARR(i, 0) = ""
            LIMITS_DATA_ARR(i, 1) = ""
            LIMITS_DATA_ARR(i, 2) = ""
        Next i
        
        ' Reset the column counter.
        n = 0
        ' Advance to the next row on the worksheet.
        Set rng = rng.offset(1, 0)
        
        Application.GoTo ActiveSheet.range("A1"), True
        
        Call Clean_up_vars 'clear limit vars
        
        'Post parser_main.output_log, vbCrLf & "Total extracted limits: " & TOTAL_LIMITS & " (lower + upper limits)", False
        
        LIM_LINE = ""
        DLOG_LINE = ""
        
        Call copy_program_file(path, File) ' Removed - causes slow down in total parsing time
        
        If IsVarArrayEmpty(DLOG_LINE_ARR) = False Then Erase DLOG_LINE_ARR '1.1.2.7
        DLOG_INDEX = 0 '1.1.2.7
        If IsVarArrayEmpty(SUB_LINES) = False Then Erase SUB_LINES
        If IsVarArrayEmpty(Limit_Array) = False Then Erase Limit_Array
        If IsVarArrayEmpty(DATA_ARR) = False Then Erase DATA_ARR
        If IsVarArrayEmpty(DATA_ARR_LineNum) = False Then Erase DATA_ARR_LineNum
        If IsVarArrayEmpty(LOADED_SUBS) = False Then Erase LOADED_SUBS
        
        LAST_LINE_SEARCHED = 0

NEXT_FILE:

    Next File
    
    'Call OptimizeCode_End
    
    parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" & " - Parsing Complete"
            
    Post parser_main.output_log, vbCrLf & "-----------------------------------", False
    If file_cnt > 1 Then
        Post parser_main.output_log, vbCrLf & "Parsing of programs complete!", False
        'parser_main.output_log.Value = "Parsing of program(s) complete!"
    ElseIf file_cnt = 1 Then
        Post parser_main.output_log, vbCrLf & "Parsing of program complete!", False
    Else
        Post parser_main.output_log, vbCrLf & "No programs found to process.", False
    End If
    Post parser_main.output_log, vbCrLf & "-----------------------------------", False

    EndTime = Now
    Elapsed = EndTime - StartTime
    Post parser_main.output_log, vbCrLf & "Elapsed time: " & Format(Elapsed, "hh:mm:ss") & " (hh:mm:ss)", False

    Worksheets("Home").Activate
    If file_cnt > 0 Then
        MsgBox "Parsing of program(s) complete!", vbInformation, "Notification"
    Else
        MsgBox "No valid LTX programs found! Please check if your directory is correct. Or try renaming your program to *.txt.", vbCritical, "Notification"
    End If
    
    ' Set focus to msgbox
    'AppActivate Application.Caption
    'DoEvents

End Function
